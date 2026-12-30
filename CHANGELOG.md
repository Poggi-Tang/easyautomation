# Changelog

Release notes and upgrade instructions.

## [Unreleased]

## [1.2.0] - 2026-11-25

### 从参考资料学习业务流程

- 导入手册、测试用例、脑图或网页时，AI 提取业务流程，保存入口、前置条件、操作步骤、预期结果及参考来源。资料整理后归档，后续学习使用已保存的业务流程。参考资料的启用和停用开关已移除。
- 在 **软件 → 业务流程** 查看匹配状态。找到可运行的组合动作时显示 **已学习**，可以从流程详情打开组合动作。没有匹配时显示 **待学习**。
- 选中流程，点击 **学习业务流程**，即可从已绑定的软件主窗口开始探索，无需先划区域。经界面操作验证预期结果后，系统会保存并关联组合动作。自动归档统一使用 `【模块】功能点-分支` 命名。

### 升级

- 旧版已导入的参考资料可以在 **使用知识 → 参考资料** 中点击 **重新整理**，从原件提取业务流程。
- GUI 用户下载并完整解压 `easy-uiauto-gui-win-x64.zip`，运行 `setup.bat`。离线安装使用 `easy-uiauto-offline-win-x64.zip`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.2.0"`，升级后重启 MCP 服务。

## [1.1.6] - 2026-11-24

### 窗口识别与深度学习

- 扫描时可用 `list_windows` 返回的 `window_handle` 精确选择同标题窗口，按当前 Win32 标题校验，不把 Qt 的 UIA `Name` 当作窗口标题。Qt 菜单弹窗不再被单独扫成页面；请从主窗口的菜单入口学习展开内容。找不到唯一窗口时会返回候选窗口的类名、进程 ID 和句柄。
- 截图和学习会检查窗口是否最小化；截图前重新确认窗口身份和可见范围，避免采到旧位置或无效画面。
- 深度学习在规划通过后才保留新观察；规划失败时回退临时归档，保留原记录和参考图。如果不可重复的操作已经执行、但未能确认结果，会提示先核对界面，不自动重试。兼容模型将布尔值 `terminal` 写成 `"true"` 或 `"false"`。

### 视觉候选与参考资料

- 同图恢复的重复图标若未绑定到 UIA 控件，只作为检测证据，不再自动生成「Repeated graphic candidate」控件记录。图片定位仍要求在目标范围内唯一匹配；图片打不开、任一边不足 8 像素或缺少匹配细节时，会说明原因。
- 缩短参考资料缓存和扫描图像路径，减少 Windows 长路径写入失败。参考资料分段理解遇到回答截断时，会拆分重读并缓存成功的片段；仍有缺段时会明确报错，不覆盖原控件说明。

### 升级与旧知识库

- GUI 用户安装新版后重启；Python / MCP 用户可运行 `python -m pip install -U "easy-uiauto[full]==1.1.6"`，再重启 MCP 服务。
- 升级不会自动清理旧知识库。请先备份，再按[历史学习知识修复与转换指南](https://github.com/Poggi-Tang/easyautomation/blob/v1.1.6/docs/legacy-knowledge-repair.zh-CN.md)盘点和定向重学。保留人工划分的区域，定位优先使用实测 UIA 属性，图片兜底，不用旧坐标或尺寸作为定位依据。

## [1.1.5] - 2026-11-19

### 深度学习与控件说明

- 选定区域优先按 UIA 属性重新定位；属性匹配不到时仅接受唯一的参考图匹配。旧坐标、窗口尺寸和兄弟序号不再用于确认区域身份，找不到或匹配不唯一时保留进度，不扩大扫描范围。
- 深度学习新归档的控件、菜单和对话框只以属性和图片作为定位依据，不保存定位坐标。保留入口归属和操作证据；旧手绘布局继续用于区域总览和基本学习。
- 改进搜索框和其他可编辑控件的探索与动作覆盖检查。聚焦或校验不算完成输入；本地搜索可用可见条目作为测试词，并核对是否恢复了原值。涉及实际创建、保存等提交仍需授权和必要的测试输入。
- AI 和本地生成的控件功能说明使用简体中文，保留 UIA 原名、技术标识及手工维护的说明。

### 安装与升级

- 改进源码 GUI 启动和依赖准备。GUI 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后运行 `setup.bat`；完整离线安装使用 `easy-uiauto-offline-win-x64.zip`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.5"`；升级后重启 GUI 和 MCP 服务。无需清空已有知识库。

## [1.1.4] - 2026-11-16

### 窗口尺寸与学习状态

- 窗口尺寸变化后，有原生定位的区域按当前控件边界扫描，核对身份、范围和区域重叠；手绘区域在参考图确认只是缩放后映射坐标。保留原布局、区域归属和控件属性，无法确认时只要求检查边界。
- 深度学习增加原生控件状态与图像证据匹配，容忍画面缩放及少量重绘差异，继续学习、扫描稳定性和返回起点使用同一判断。输入值、选中状态、窗口归属或明显图像内容不同仍不会自动合并；多个匹配结果不自动选取。
- 旧学习记录可用实际操作前截图和重新定位的控件恢复匹配；证据不足时提示选择“改进学习结果”重新观察，避免把所有状态不匹配都解释为软件更新。
- 学习途中缩放窗口时刷新当前截图和控件坐标，复用原状态及完成记录；历史图像匹配证据只用于本地判断，不作为大段编码文本发送给规划模型。

### 知识树删除

- 删除区域或父控件时，一并归档树下所有子区域、控件，以及被弹窗区域替代显示的原始容器记录，避免刷新后重建。折叠或搜索隐藏的子项也包含在内，父子多选自动去重。
- 删除确认显示包含子项的总记录数；确认后的子节点变化会阻止操作，删除或索引更新失败时恢复原记录。树外记录和图片保留。GUI 与 Python 共用级联归档逻辑，Python 可通过 `recursive=False` 保留原先只删除所选项的行为。

### 验证

- 回归覆盖窗口放大与缩回、区域范围限制、轻微重绘与实际状态变化、历史学习记录复用、菜单弹窗，以及父子节点归档和失败恢复。使用模拟桌面和模型 API 边界验证，未据此宣称所有目标软件均已实测。

### 安装与升级

- GUI 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后运行 `setup.bat`；源码用户拉取 `main` 后重新运行 `setup.bat`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.4"`；完整离线安装使用 `easy-uiauto-offline-win-x64.zip`。升级后重启 GUI 和 MCP 服务。
- 已有知识库和学习进度可以继续使用，无需清空。旧状态证据不足时可选“改进学习结果”重新观察；手绘区域无法确认新边界时，先核对并确认区域。
- 删除父节点现在会包含折叠或搜索隐藏的所有子项，请核对确认框中的记录总数；原记录归档，图片保留。此更新不自动清理旧版本遗留的重复或无关区域。

## [1.1.3] - 2026-11-16

### 深度学习范围修复

- 修复区域或单控件深度学习在区域定位、边界、状态失效时退回整窗划区的问题。现在停止越界扫描并报告原因，保留进度，等待重新确认区域。
- 主窗口处于前台时，忽略事先存在的无关工具窗口。新弹窗必须有当前学习范围内操作的前后证据，才会采集并记录入口归属；用户明确选定的弹窗区域、当前学习记录中的已知弹窗仍可学习或继续。
- 同一对话框内填写内容等操作产生新状态时，复用已有区域；已划分的对话框区域仍限制在所选范围。窗口尺寸变化时提示重新确认，不覆盖原布局。
- 修复单控件起点只观察入口时遗漏其他已知入口限制的问题。后续分支不能通过可见的同区域控件或多步动作转去无关入口。
- GUI、MCP 与 Python 共用上述范围检查。已有学习进度和历史区域保留，不自动删除旧版本生成的不相干区域。

### 验证

- 深度学习、区域范围、Qt 菜单、单控件学习、再次学习及 GUI 相关回归测试共 167 项通过。桌面和模型 API 边界使用模拟场景验证，未据此宣称所有目标软件均已实测。

### 安装与升级

- GUI 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击 `setup.bat`；源码用户拉取 `main` 后重新运行 `setup.bat`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.3"`；完整离线安装使用 `easy-uiauto-offline-win-x64.zip`。升级后重启 GUI 和 MCP 服务。
- 已有知识库可继续使用。恢复学习起点后选择“继续学习”；若提示区域定位、边界或状态已变化，请先核对并重新确认区域。旧的不相干区域需自行检查后删除，新版本不会批量清理历史记录。

## [1.1.2] - 2026-11-16

### 图像识别与标注

- 修复 GUI 默认本地学习使用普通 UI 规则时，模型画布大量漏检且把完整元件缩成局部线条的问题。浅色画布内至少三个独立图形具有外部连线证据时，自动使用框图的轮廓、彩色主体和母线恢复，并按画布边界与菜单、输入框、元件面板隔离；带边框的小画布也适用。GUI、MCP、CLI、Python 共用该流程，`ui-fusion.json` 记录判定与替换证据。
- 修复大图补检跳过超长、超宽内容区的问题。按原始分辨率分块，使用重叠边缘覆盖跨块小控件，按需运行多张补检图并复用模型；保留每块的原图映射和检测记录，耗时可能增加。
- 元件面板在分组、行列间距与非文字像素证据满足规则时，按完整单元格补齐漏检并统一标注框尺寸。内部文字和符号保留为识别证据，不再重复输出控件；整组大框合并到单元格，矩形修正不再把元件框缩到内部图形。空白格不补框，普通文字表格不按元件处理；布局补检结果仍需核对控件含义和可执行性。

### 区域与控件学习

- 修复深度学习在同一内容区出现新框图等内容后另建状态页、重新自动划区的问题。主窗口、区域边界及状态条件仍有效时，继续使用手动区域，只扫描该区域并复用已有控件；新控件保存到达它的操作路径。独立弹窗和已改变的布局保留单独状态，窗口尺寸变化时提示重新确认边界。历史重复页面和控件不会自动迁移或删除。
- 修复“验证定位”及控件执行成功后仍显示“图片定位待验证”的问题。保存实际定位方式与验证结果，知识树据此更新状态；修改定位信息或参考图片配置后旧验证失效，功能确认与运行隔离保持独立。
- 修复元件库学习将同一个列表项、树项拆成元件和文字控件的问题。图形、文字命中同一原生元件，或文字/图标经原生父子关系确认属于该元件时，只保存一个操作目标，附属内容作为识别证据；独立按钮、输入框和可交互子项仍分别保存。重新学习会归档有本次证据确认、未被引用且未经人工修改或执行的旧重复记录，并保留原记录和图片。
- GUI 支持删除历史自动生成的真实区域，工具栏、右键菜单和 Delete 使用同一规则。分类节点和区域状态分组显示不可删除的原因；删除区域只归档所选记录，保留未选中的控件并解除直属归属，不重新分配其他区域的控件。

### 安装兼容性

- 修复通过 `pip --user` 安装或从源码启动时，YOLO 设备检查因隔离模式无法读取现有包路径而误报运行环境缺失的问题。独立 GUI 包继续使用隔离的推理环境。
- YOLO 设备检查失败时显示子进程退出码和具体导入 / DLL 错误，方便定位缺失依赖。

### 验证与适用范围

- 图像识别及本地学习相关回归测试 199 项通过。
- 使用 GUI 实际调用的默认 `ui` 流程重新推理公开 IEEE9 样例：图形结果由 17 个恢复到 42 个，文字 102 处；42 个图形框及全部文字内容、位置与仓库中的框图参考结果一致。本机 CPU 实测约 60 秒，耗时随机器和图片变化。
- 元件面板样例按完整单元格核对为 74/74；这是该样例的检测覆盖情况，不代表任意软件或图片的准确率。图像框本身也不等于可执行控件，仍需确认语义并验证定位。
- 自动画布恢复需要浅色背景及至少三个相互连通的独立图形证据；证据不足时保留普通 UI 识别，也可显式使用 `block-diagram`。补检不读取人工核对坐标，不新增模型推理服务依赖。

### 安装与升级

- GUI 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击 `setup.bat`；源码用户拉取 `main` 后重新运行 `setup.bat`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.2"`；完整离线安装使用 `easy-uiauto-offline-win-x64.zip`。升级后重启 GUI 和 MCP 服务，并运行 `easy_uiauto --install-codex-skills` 更新配套 Skill。
- 已有知识库可继续使用。识别修复在重新学习或重新标注后生效；原先未保存验证证据的控件需重新“验证定位”或执行。历史重复页面不会自动清理，删除区域前请确认所选记录。
- GUI 包默认附带 CPU 推理环境，NVIDIA 用户仍可通过 `setup.bat -Gpu` 安装可选 CUDA 依赖。

## [1.1.1] - 2026-11-15

### Qt 菜单学习修复

- 修复 Qt 独立菜单弹窗在 `expand-control` 和 `deep-learn-control` 中遗漏菜单项的问题。打开菜单后，读取已绑定弹窗中的可见 UIA 菜单项，将它们纳入当前观察，供后续交互使用。
- 保留弹窗定位路径与窗口上下文，将菜单子区域挂在打开它的控件下；GUI 控件树不再把这些子区域重复显示在根部。
- 展开菜单时只扫描当前弹窗，不再重新采集主窗口；单控件深度学习在起点验证所选入口，菜单观察复用主页面的子区域，不再另建菜单状态页。
- 菜单项的 `region_id` 和命令前缀指向父控件下的子区域。按弹窗及完整定位区分工具栏中的同名 QAction；旧独立菜单页中可唯一匹配的控件保留 ID 并迁入子区域，重复学习复用记录。历史记录有歧义时明确报告，不按名称强行合并。
- 支持 Qt `KMenu` / `QMenu`、Win32 菜单及 Qt 下拉列表中 UIA 提供的可见菜单项或列表项；菜单命令在其所属应用的弹窗内解析 LOCATION。
- 修复 MCP `activate_window` 在 Win32 标题与 UIA 名称不一致时无法置前的问题，显式置前按原生标题选择唯一窗口。
- 重新观察只提供当前可见的菜单项；不把历史记录或未展开的子菜单当作当前可执行控件。读取达到数量、层级或时间上限时报告未完整覆盖。

### YOLO GPU 支持

- YOLO 支持自动选择 CPU / NVIDIA CUDA，以及指定 GPU 编号；GUI、MCP、CLI 和 Python 共用设备配置。自动模式在 CUDA 不可用或推理失败时回退 CPU 并记录原因，明确指定 GPU 时返回错误。OCR 仍使用 CPU。
- 新增 `setup.bat -Gpu` 可选安装：独立保存 CUDA 依赖，通过真实 YOLO 推理后才启用，失败保留原环境；支持恢复 CPU 和移动完整 GUI 目录。
- 将中英文文档与配置提示中的模型名称统一为“多模态模型 / multimodal model”。

### 安装与升级

- GUI 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击 `setup.bat`；源码用户拉取 `main` 后重新运行 `setup.bat`。
- Python / MCP 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.1"`。完整离线安装使用 `easy-uiauto-offline-win-x64.zip`；升级后重启 GUI 和 MCP 服务。
- 已有知识库可以继续使用。此前菜单学习受阻的任务，恢复到原起点后选择“继续学习”；需重新分析已有结果时选择“改进”，或重新运行该控件的展开学习。新菜单项会在重新观察后写入知识库。不会自动批量清理旧版本已经产生的重复记录或删除历史页面。
- 默认安装仍使用 CPU；NVIDIA 用户可运行 `setup.bat -Gpu` 下载 CUDA 依赖。GPU 使用条件和设备选择见 [GPU 使用说明](docs/yolo-gpu.zh-CN.md)。

## [1.1.0] - 2026-11-15

### 使用入口与密钥保护

- 中英文 README 按“选择软件 → 划分区域 → 学习控件 → 编排流程 → 执行复用”介绍 GUI；补充各功能的 API 依赖、离线条件和发送的数据范围。
- API Key 在 Qt GUI 和独立配置窗口中默认隐藏，可临时显示；新保存的 Key 使用 Windows 凭据管理器，GUI、MCP 与 Python 读取同一份配置。
- 兼容已有环境变量和本应用的旧 MCP 配置；成功保存后清除旧用户环境变量中的 Key，失败时恢复原设置，不降级为明文保存。
- 扫描、定位、参考资料与操作响应解释不再回显服务商错误正文或含敏感信息的异常原因。
- Git 提交身份使用 Poggi-Tang；增加历史作者映射，不改写已发布提交。
- 发布前校验源码、锁文件、中英文 README、更新说明和标签版本；移除旧的 master 自动发布入口，统一通过版本标签构建和发布。锁文件更新到未撤回的 pypdfium2 5.15.2。

### 共享知识库与控件学习

- 将 GUI、共享知识库及授权说明同步到默认 `main` 分支；一键安装示例和项目文档链接统一指向主分支。
- 采用个人免费、企业付费授权，GUI、MCP、Python API 和配套工具使用同一政策；增加企业授权、定制开发、安装部署、代配置及使用方案服务说明。
- 更新中英文 README、Python 包许可元数据和 GUI 分发说明；授权费、实施服务费及维护支持费分别约定。

- GUI、MCP、Python 统一使用现有 Markdown 知识库；旧 `upsert_control_record` 与 mixed 自动采集不再依赖外接向量存储，动作返回中明确报告入库结果。
- 增加旧 JSON/JSONL 控件记录预览与迁移，保留原文件、人工修改及隔离状态；缺少验证证据的记录保持已采集。
- 知识检索、命令执行与整窗学习支持指定 `vault`；Python 公开导出 `KnowledgeLibrary`，索引随记录变更自动失效重建。
- GUI 在后台检测其他入口的写入并增量更新节点，保护未保存输入，拒绝覆盖同一记录的外部修改；同步共享知识库文档及两个 Skill。

- 新增控件级深度学习：在控件工具栏或右键菜单启动，从所选入口继续探索菜单、弹窗和后续流程，自动归档区域、控件和组合动作。
- 单控件学习独立保存进度，支持首次学习、继续、改进和软件更新适配；Agent 可使用 `deep-learn-control`。
- 修复指定控件改进时跳过后续新控件的问题；保留未选入口的历史结果，未完成的后续分支计入学习报告。

### 安装与升级

- 源码、GUI ZIP、完整离线包和 PyPI 使用同一个 1.1.0 版本。只使用 GUI 时下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击 `setup.bat`。
- 源码用户拉取默认 `main` 分支后重新运行 `setup.bat`。Python 用户运行 `python -m pip install -U "easy-uiauto[full]==1.1.0"`；MCP 用户同时更新配套 Skill 并重启服务。
- GUI、MCP 与 Python 一起升级后再保存 API 配置；旧版本不支持凭据管理器。已有知识库和人工标注可继续使用。
- 个人免费包括独立开发者自己的商业项目；企业业务、企业内部使用及企业委托工作需要付费授权。定制、部署和代配置服务另行约定。联系微信 `AXMISSZJY`。

### 验证

- Windows / Python 3.13 全量测试：1381 项通过，1 项因账户不支持符号链接而跳过。
- 新增凭据真实读写、失败回滚、旧配置读取、默认遮蔽及服务端错误脱敏回归；发布前检查版本一致性和安装包中的许可证与密钥存储模块。

## [1.0.2] - 2026-11-13

### 新增与改进

- GUI 支持基本学习、深度学习和再次学习：基本学习只扫描并分析语义，深度学习探索区域内的交互分支，再次学习可继续未完成任务、改进已有结果或适配软件更新。
- 深度学习会把新区域、控件和组合动作自动归档，并复用汇合分支的公共步骤；GUI 也支持手动补录控件和组合动作。
- 学习进度、分支状态、人工修改和验证结果会持久化，Agent 与 GUI 可以继续使用同一知识库。

### 修复内容

- 修复区域学习在窗口内容相似时误合并页面、截图被后续页面覆盖的问题；现在会校验窗口身份、布局和图像证据，并保留旧页面与标注图到 `history/pages/`。
- 修复应用绑定和页面元数据在重新初始化时丢失的问题；旧元数据会与最新正文合并保存。
- 兼容 Qt UIA `Name` 与 Win32 标题不一致的窗口，并兼容旧知识库记录。
- 修复效果学习重新模糊匹配同名窗口导致的串线，改为按窗口句柄、进程和窗口类跟踪观察对象。
- 修复单个控件学习失败中断整批学习的问题；失败观察会保留，其他控件继续处理。
- 增强权限诊断，报告进程完整性级别和 UIAccess；尺寸错误现在包含记录尺寸、当前尺寸、句柄和坐标来源。

### 验证与升级

- 新增 1.0.1 缺陷反馈回归测试；相关回归测试结果为 284 passed、1 skipped，跳过项是当前 Windows 账户无法创建符号链接。
- 使用 MCP 或 Agent 前请重启 MCP 服务；使用 GUI 请下载新的 `easy-uiauto-gui-win-x64.zip` 或重新运行仓库中的 `setup.bat`。
- 旧版本知识库可以直接升级，页面历史和已有人工标注会保留。

## [1.0.1] - 2026-11-12

### 更新内容

- 改善选择区域、保存属性和切换节点时的 GUI 响应：知识树增量更新，文件保存、
  数据整理和图片读取移到后台，保留当前选择与展开状态。
- 取消本地参考资料的 40 MB 文件大小限制。使用分块复制和校验，PDF 按页提取，
  Word/XMind 只解析正文；网页下载仍限制为 256 MB，页数和文本长度限制保留。
- 新增六个 MCP 接口，支持读取 GUI 知识库、检查本地模型、启动/查询/停止学习任务，
  以及保存组合动作。Agent 可参考人工说明、已划分区域和导入资料，将控件写入对应区域。
- 组合动作引用已有控件，支持参数和检查条件。缺少绑定时保存为草稿；定义可运行与
  实际执行验证分别记录，修改定义后旧运行证据会标记为过期。
- 更新学习 Skill 和中英文 README，补充 Agent 学习与归档示例，删去重复介绍、
  空泛措辞和残留的对话指令。

### 安装与更新

- 只使用 GUI：下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击 `setup.bat`。
- 从源码使用：拉取 `uiauto-gui` 分支最新代码，再运行根目录的 `setup.bat`。
- 使用 MCP 和 Agent：更新完整安装，或运行 `python -m pip install -U "easy-uiauto[full]==1.0.1"`；
  再运行 `easy_uiauto --install-codex-skills` 更新配套技能，并重启 MCP 服务。
  基础区域学习使用本地 YOLO＋RapidOCR；参考资料整理和说明补充需要配置 API。
- Agent 与 GUI 应使用同一个知识库目录。Agent 写入完成后，在 GUI 保存当前编辑并刷新。

### Validation

- 1,204 tests passed on Windows with Python 3.13; one symlink test was skipped
  because this account cannot create symlinks.
- The new MCP tools passed a STDIO connection check; the bundled learning skill passed validation.

## [1.0.0] - 2026-11-12

### 使用方式 / Getting started

- Windows x64 用户下载 `easy-uiauto-gui-win-x64.zip`，完整解压后双击
  `setup.bat`。包内包含 Python、Qt、CPU 推理环境、YOLO 和 OCR 模型，
  自动创建桌面快捷方式，本地功能无需联网或预装 Python。
- 使用源码时，拉取 `uiauto-gui` 分支后双击根目录 `setup.bat`，首次联网
  自动安装当前源码及完整依赖。更新源码后再次运行即可更新安装。
- Python users can install `easy-uiauto[gui]` and run `easy_uiauto_library`;
  `easy-uiauto[full]` includes the GUI, MCP and image-processing dependencies.
  `install-full.cmd` and the complete offline deployment ZIP remain available.

### Added

- Introduce the PySide6 knowledge manager with application knowledge, control
  libraries, Tab states, reusable action sequences, assertions and runtime evidence.
- Add window/region picking, control learning, menu replay, editable control
  properties, reference imports and configurable knowledge directories.
- Add a consistent set of 50 SVG icons and a unified local-model dialog with
  editable paths, file selection, checksum verification and background downloads.
- Add one-click source setup, desktop shortcuts and a complete offline GUI ZIP
  with the Python runtime, Qt, CPU inference dependencies and all three models.

### Fixed

- Prevent the toolbar's overflow button from briefly appearing as a separate
  window and taking focus while switching or editing records.
- Build source installations with an isolated Python interpreter, avoiding
  interference from existing Python environments and installing the current checkout.
- Reinstall changed source even when its package version is unchanged, and include
  OCR models explicitly so first use does not depend on a background model download.

### Notes

- GUI source development remains on `uiauto-gui`; the default `main` branch is unchanged.
- Reference understanding and generated descriptions require a configured API;
  local control learning, OCR and replay use the bundled runtime.

## [0.9.13] - 2026-10-30

### Fixed

- Enable the UTF-8 process code page in portable Tesseract while preserving its
  original application manifest, so Chinese model paths work on English Windows.

## [0.9.12] - 2026-10-30

### Fixed

- Force UTF-8 in Windows setup subprocesses and launchers so Chinese paths also
  work on English Windows. Disable pip progress rendering during offline setup.
- Validate complete offline installation and inference before publishing packages.

## [0.9.11] - 2026-10-30

### Added

- Add complete Windows x64 installation and offline download launchers, with a
  dedicated Python runtime, CPU PyTorch, all dependencies, YOLO weights, portable
  Tesseract, English/Chinese OCR data, the configuration app and bundled skills.
- Add `easy_uiauto_setup install`, `download`, `install-offline` and `verify`.
  Verify file hashes, install offline from a complete locked wheelhouse, and
  check dependencies, OCR recognition and YOLO inference before completion.
- Add a `full` Python extra covering MCP, local image annotation and vision tools.

### Fixed

- Support non-ASCII Windows installation paths when loading YOLO weights and
  checking installed Tesseract languages.
- Simplify the IEEE9 examples and release documentation.

## [0.9.10] - 2026-10-30

### Fixed

- Preserve compact toolbar and dock icons when low-confidence OCR reads their
  artwork as letters or symbols. Merge repeated scale observations and reject
  closed text-glyph fragments instead of promoting them to checkbox controls.
- Separate repeated tree arrows/prefix icons, leading search magnifiers and
  repeated filled markers from OCR captions, retaining original text and bounds.
- Reject blank UI proposals supported only by neighboring pixels in their 2px
  context. Preserve empty inputs/checkboxes only when their complete matched
  closed border is visible there. Audit inside/context counts and border support.

### Added

- Add an IEEE9 image annotation example with the input image, annotated results
  and coordinate exports to the English and Chinese READMEs.
- Add a bounded native-scale detail pass for large UI screenshots. Pack populated
  regions into one extra 1280px inference with the already loaded YOLO model;
  retain whole-image IDs, map coordinates back and audit omitted/edge regions.
  Export detail-input.png and detail-recovery.json; expose detail_recovery=False
  and --no-detail-recovery to opt out. Model-diagram profiles keep their pipeline.

### Changed

- Preserve the original square YOLO input by default to prioritize annotation
  quality. Run UI YOLO and OCR concurrently within one CPU thread budget
  (default 3+1); single-thread and model-diagram runs stay sequential.
  Reduced stride-aligned padding is an experimental opt-in via
  --rectangular-inference or rectangular_inference=True; it can change raw
  predictions. Keep --square-inference for compatibility and use
  --sequential-inference / parallel_inference=False for scheduling comparisons.
  Export input shapes and inference scheduling/timing evidence.

## [0.9.9] - 2026-10-29

### Added

- Add a standalone Windows Tk configuration EXE and `easy_uiauto_config` GUI
  entry point for the knowledge directory, API URL, visible API Key and editable
  model dropdown. Fetch the provider's model list in a background thread.
- Persist the four settings to the Windows user environment. Read the knowledge
  directory dynamically, matching the existing API configuration behavior.
- Add a reproducible PyInstaller build script for the standalone EXE.
- Bundle the Windows x64 configuration EXE in wheels and source distributions,
  launch it through `easy_uiauto_config`, and verify package contents in CI and
  the tag publication workflow before uploading distributions.
- Add conservative local rectangle-edge cropping for window images, preserve
  physical coordinate offsets, and use Windows visible frame bounds to exclude
  invisible resize margins. Expose `crop_window_image` and
  `take_window_screenshot`, including final capture bounds and crop offsets.

### Changed

- Separate grid/list layout proposals from atomic UI controls, fit compact icons,
  merge independently confirmed symbolic OCR duplicates, and recover supported
  scroll thumbs and magnifier details. Protect long shallow input/button borders
  and provide dense UI previews with readable adjacent labels.
- Validate UI proposal pixels before keeping blank regions, protect compact
  bordered controls from OCR deduplication, and recover repeated small icons
  from same-image templates. Audit filtering, merged YOLO IDs, OCR conflicts and
  template scores in `ui-fusion.json` while retaining raw model outputs.
- Align the CMD/Python image entry point's default profile with MCP's `ui` profile;
  control and electrical model diagrams share the `block-diagram` profile.
- Raise the default local YOLO threshold to 0.1 and enable closed-rectangle snapping
  for graphic boxes. Preserve raw predictions, stable labels and all coordinate
  representations; export before/after images and fitting diagnostics. Add
  `profile="rectangles"` for refining saved results without another model request.
- Recommend YOLOv9-E + RapidOCR PP-OCRv6 for saved-image annotations based on the
  project's screenshot comparison. Make `analyze_ui_image` local by default;
  retain configured remote vision behind explicit `engine="api"`.
- Crop reliable window frames before image annotation by default, save the actual
  recognition input and original-image offsets, and expose opt-out flags. Keep
  generic icon foreground correction explicit to avoid shrinking input fields.
- Document exact official model weights, local dependency installation, both
  engines, and matching MCP/CLI usage in the English and Chinese READMEs and skill.

### Removed

- Remove the separate `circuit` profile from CMD, Python and MCP image analysis
  and correction. Use `block-diagram` for both control and electrical model
  diagrams. Retain shared component geometry under `component_geometry` and
  advertise only supported profile values in MCP schemas.

## [0.9.8] - 2026-10-28

### Fixed

- Align automation test doubles with the shared Controller/uiautomation input,
  preview lifecycle and foreground activation interfaces introduced in 0.9.7.
- Check that an unconfirmed ValuePattern write is never repeated via clipboard
  paste. Keep the existing Windows test matrix as the PyPI publication gate.

## [0.9.7] - 2026-10-28

### Changed

- Route learned UI commands and recorder replay through shared Controller actions
  backed by uiautomation, including verified targets, coordinate targets, keyboard,
  text clipboard, recovery input and window activation.
- Show Controller/ScreenLineBox target previews during deep exploration by default.
  Acknowledge preview visibility and closure before screenshots; expose
  `highlight=false` / `--no-highlight` for effect learning and exploration.
- Preserve action failures and distinguish attempted input from confirmed results.
  Do not repeat an unconfirmed ValuePattern write using a second input method.
- Remove emoji decorations from the English and Chinese READMEs.
- Refresh the contact QR code image used by both READMEs.

### Fixed

- Bound recorder highlight queue processing, coalesce display updates, cancel Tk
  callbacks on shutdown, guard joins of unstarted UI threads and always signal
  cleanup completion. Keep recording independent of the UI knowledge vault.
- Initialize UIAutomation in the MCP background scan/exploration threads.

## [0.9.6] - 2026-10-26

### Fixed

- Restore live recorder highlighting by tracking UIA controls in the recorder
  process, so the outline follows each selected control and avoids cross-process
  XPath lookups.
- Cancel pending highlight tracking callbacks during cleanup so ESC closes the
  highlight window cleanly.

## [0.9.5] - 2026-10-26

### Fixed

- Start the isolated highlight worker without hiding the active Python
  interpreter's configured site-packages. This supports PyCharm environments
  that install runtime dependencies in the user site while still loading the
  exact easy-uiauto source package selected by the parent process.

## [0.9.4] - 2026-10-26

### Fixed

- Keep recording responsive when cross-process XPath tracking cannot resolve
  a live UIA window. Send a serializable control rectangle first so the
  highlight is shown immediately while the recorded mouse and keyboard
  listeners continue working.

## [0.9.3] - 2026-10-26

### Fixed

- Ship the recording highlighter and its worker together. Run Tk in a private
  interpreter and bootstrap the same installed package under isolated Python,
  including editable installations and calls from unrelated working directories.
- Detect missing workers and early child exits immediately, preserve startup
  errors, and stop/join only listeners that actually started. Always clean up the
  overlay, make repeated stop calls harmless and propagate recording failures
  to the caller. Honor `run_record(write_file=False)` without creating a file.
- Keep highlight bars click-through and non-activating. Use native window hit
  testing for occlusion instead of repeatedly discovering unrelated UIA controls.

## [0.9.2] - 2026-10-26

### Fixed

- Export all MCP tools from `easy_uiauto.mcp` with editor-visible signatures,
  lazy loading and optional progress contexts for ordinary async Python calls.
  Add import documentation and a runnable example. Resolve named controls and
  UIA readiness probes through native window handles instead of desktop traversal.
- Match contiguous OCR phrases across Tesseract word boxes without joining
  separate rows, distant labels or low-confidence words. Keep omitted drag
  source/destination XPaths as valid empty arrays.
- Inspect control trees through Win32-selected window handles in disposable UIA
  workers. Enforce a total node/time budget, stop child enumeration at the depth
  limit, report partial checkpoints on timeout and preserve foreground/layout.
- Bound control image states on disk, deduplicate new interaction PNGs by content,
  and automatically expire old interaction image sets while retaining textual
  history. Preserve referenced evidence, manual retention and recent failures;
  serialize cooperating writers and collection across MCP processes. Add
  `cleanup_ui_knowledge_images` with a dry-run default for existing vaults.
- Cross-check native action labels with visual semantics before generating or
  running commands. Preserve conflicting observations without executing their
  inferred intent; recover named menu actions from bounded native UIA evidence.
- Limit interactive candidates to controls observed in the current scan, count
  parent actions toward the exploration budget, and invalidate learned effects
  when a control's intent changes.
- Recover through an enabled owned modal when its owner is disabled; do not send
  browser-back keys as a generic recovery step. Preserve the application's main
  window name while learning owned dialogs.
- Extend native identity checks to checkbox/radio actions and labeled search /
  replacement inputs. Reject unresolved known action identities and recheck
  parent candidate lists after recursive exploration.
- Preserve runtime quarantine and failure evidence across rescans, semantic
  teaching and index rebuilds. Add explicit non-mutating control revalidation.
- Skip previously attempted interactions during automatic exploration, preserve
  learned effect evidence, exclude window-state controls and stop on interference.
- Restore only minimized windows during scanner activation; preserve maximized
  layout and verify that the target actually obtained the foreground.
- Skip disabled actions and new-document/window commands without an Escape
  reversal during exploration. Withhold parent recovery input after nested
  discovery stops, including interference and failed recovery.

## [0.9.1] - 2026-10-23

### Fixed

- Find learning targets, desktop shell roots and new popup handles with Win32
  enumeration before binding target UIA controls. Read window-state snapshots
  directly from Win32, avoiding desktop UIA root enumeration that can block on
  unrelated unresponsive providers. Report window lookup as a separate stage.
- Recover colored diagram bodies with hue-independent foreground components,
  including multicolor symbols, polygons and adjacent closed ports. Keep OCR
  text and neutral connecting wires separate from component bounds.
- Suppress busbar details misread as grounds and caption-only wire-loop tags;
  detect neutral mux bars and tag outlines interrupted by touching text.
- Retain unmatched YOLO graphic proposals with non-text pixel evidence and
  expose candidate rejection reasons, color evidence and fusion timings.

## [0.9.0] - 2026-10-23

### Added

- Add a local `easy_uiauto_image` CLI and checkout CMD launcher, exporting text,
  graphic and combined annotations, coordinates, raw detections, logs and an HTML
  viewer using cached OmniParser YOLOv9-E and RapidOCR PP-OCRv6 models on CPU.
- Add `analyze_ui_image` for saved UI screenshots, returning numbered annotations,
  semantic observations, pixel/normalized rectangles, centers, and a JSON artifact
  without desktop access, UIA verification, generated commands, or vault updates.
- Add local `correct_ui_image_annotations` with selected-icon pixel fitting and
  explicit rectangles; preserve IDs, raw model evidence, styles and old artifacts.
- Add circuit-symbol correction from original pixels, geometry-based duplicate
  fusion and opt-in recovery of missing busbars without reference annotations.

### Fixed

- Recover missed small text inside closed control frames using cached detector
  proposals and agreeing original/enlarged recognition; preserve baseline OCR IDs,
  reject connected strokes and export recovery evidence and timing.
- Distinguish saved-image graphic/text boxes with blue `G` and orange `T` labels;
  keep labels adjacent to their own edges and record canvas offsets when needed.
- Preserve text as independent controls, including labels/values overlapping
  graphics; keep text observations separate from circuit-outline fitting.
- Avoid near-identical trailing image tiles; preserve cross-tile evidence while
  deduplicating strongly overlapping geometry despite model role/type variation.
- Fit complete block-diagram outlines, tags, ellipses, terminals and grounds;
  exclude frame shadows from busbar discovery and report unresolved predictions.
- Draw one-pixel image annotations and compact labels after preview enlargement,
  retain raw model bounds, and include margins/known attached parts in full bounds.
- Prefer complete detections over clipped duplicates at screenshot tile boundaries.
- Analyze large screenshots in overlapping native-resolution tiles and supplement
  desktop coverage with Explorer's exposed items, including secondary monitors.
  Use native icon inventory and visual taskbar analysis for desktops; exclude
  occluded icons with a screen hit test instead of relying on UIA IsOffscreen.
- Reject oversized UIA ancestor matches; deduplicate only compatible overlapping
  visual detections and retain distinct entities sharing a container separately.
- Draw independent observation markers for saved visual components and preserve
  multiple repeated visual entities without overwriting their records.
- Resolve desktop locators across Explorer shell roots and never substitute an
  ancestor AutomationId for the requested leaf control.
- Isolate Win32 callback signatures from pygetwindow and detach readiness probes
  from MCP stdin to avoid Windows enumeration failures and probe timeouts.

## [0.8.0] - 2026-10-13

### Added

- Read-only MCP tools to wait for control presence, absence and enabled state,
  verify accessible text, and observe window changes from an explicit baseline.
- Separate readiness reports for UIA, OCR, image matching and remote vision.
- Typed strict control resolution and portable regression tests.

### Changed

- MCP desktop actions and locator tools return a consistent JSON outcome with
  `ok`, `code`, `message`, `verified`, `retryable` and `data`. Existing plain-text
  responses move to `message`; existing JSON payload fields remain available.
- Distinguish action execution from verified effects. Ambiguous default selectors
  require additional context or an explicit index instead of choosing the first match.
- `mouse_scroll` is a compatibility alias for `scroll`, including coordinates.

### Fixed

- Correct reversed scroll direction and propagate scrolling failures.
- Stop action batches on structured failures and preserve completed-step evidence.
- Do not send keyboard input when the requested window cannot be activated.
- Restore tag-based PyPI publishing of the tagged commit, gated by Windows tests.

## [0.7.5] - 2026-09-28

### Changed

- UIAutomation mouse and keyboard actions now pass zero operation wait time.
- Explicit mouse movements and drag actions skip gradual cursor movement, and
  text input uses zero inter-key interval.
- MCP UI clicks use zero operation wait time in both regular and fast modes.

## [0.7.4] - 2026-09-28

### Changed

- All UIAutomation control clicks and cursor moves now pass `simulateMove=False`
  by default, including text and keyboard focus actions and the MCP UI CLI.
- Window activation now locates visible top-level windows through Win32 enumeration
  and restores minimized windows before bringing them to the foreground.

## [0.7.3] - 2026-09-28

### Changed

- Top-level window lookup now checks `ClassName` and `Name` with `WindowControl`
  first, then retries by `Name` before returning `False`.
- AutomationId lookup verifies that the selector is unique within the window;
  duplicate IDs fall through to XPath, and ambiguous property fallbacks are rejected.

## [0.7.2] - 2026-08-13

### Changed

- Control lookup now uses window-scoped `AutomationId` first, contextual XPath second,
  and the `Name`/`ClassName`/`ControlType` property combination third.
- AutomationId lookup searches the complete current window instead of trusting a recorded
  XPath depth or dynamic `foundIndex`.
- Added the public `easy_uiauto.visual.segment_screen_rect` and `segment_image` Python APIs
  so local rectangle segmentation does not require MCP setup or imports.

### Fixed

- Empty XPath input no longer resolves to the desktop root as a false successful control.
- Public `find_control` now enumerates top-level UIA windows directly, avoiding slow or
  unsuccessful descendant queries for Qt application windows.
- Runtime command lookup falls back to a unique property combination only after both
  AutomationId and XPath fail.

## [0.7.1] - 2026-08-13

### Added

- Added a size-independent layout graph to `detect_visual_elements`, including sibling
  `right-of` and `below` relations, edge alignment, projection overlap, and adaptive gaps.
- Added variable-size composite groups whose bounds are recomputed from current members and
  whose layout signatures exclude element width, height, and observed content.

### Fixed

- Variable-width names and variable-height multiline content no longer need fixed geometry to
  belong to the same visual structure.
- Vertically repeated list items and adjacent table rows are kept separate instead of being
  merged into one oversized visual group.

## [0.7.0] - 2026-08-13

### Added

- Added `detect_visual_elements`, a local class-agnostic rectangle detector for coarse UIA
  canvases whose internally drawn elements have no UIA nodes.
- The detector accepts direct screen bounds or `find_control` / `get_control_at_position`
  results, captures only that rectangle, and returns absolute rectangles, parent-relative
  normalized rectangles, containment relationships, confidence, and a numbered preview.

### Changed

- Visual canvas segmentation runs locally without UIA traversal, OCR, remote AI, semantic
  classification, or model downloads. Multi-mask rectangle proposals are merged and small
  internal texture or character fragments are suppressed.

## [0.6.1] - 2026-08-13

### Added

- Added window-scoped AutomationId fast lookup with uniqueness checking before XPath traversal.
- Added `search_ui_knowledge_batch` for retrieving all controls needed by a multi-step workflow
  in one MCP call.
- Added semantic entity, observed value, dynamic-context, current-state, state-reason,
  enabling-condition, relationship, and visual-component knowledge fields.
- Visual-only names, avatars, badges, content areas, and status elements are now retained as
  searchable observations when Windows UIA has no distinct node.

### Changed

- Text commands verify UIA `SetValue` and fall back to Unicode-safe clipboard paste. A text
  command is successful only when an accessible value or exact clipboard readback confirms it.
- Disabled controls retain their potential commands and learned enabling conditions; runtime
  execution refuses them until UIA reports that the condition is satisfied.
- Scanned LOCATION records omit volatile names when AutomationId is available, while retaining
  XPath as a duplicate-ID and hierarchy fallback. Existing control IDs are reused when the
  AutomationId is unique on a learned page.
- The operation Skill batches knowledge searches, performs at most one direct runtime-context
  check, accepts a precise user send request as one-operation confirmation, and never switches
  to learning or retries an uncertain external action automatically.

## [0.6.0] - 2026-08-13

### Added

- Added a single-window, click-through overlay that can draw and number a complete page
  of controls without creating four tracking windows per control.
- Added numbered annotated page images for every learning scan and returned their vault
  paths in scan results.
- Added `show_ui_controls` and `easy_uiauto_ui show` to match the current learned page,
  box its executable or known controls, and return the corresponding command legend.
- Added target previews before single and batch semantic UI command execution, with
  configurable duration and an option to disable highlighting.
- Added MCP progress heartbeats, per-control verification counts, persistent in-process
  learning task status, and `get_ui_learning_status` for distinguishing a client wait
  timeout from a failed or still-running scan.
- Added automatic migration from absolute desktop rectangles and process-local window
  identifiers to window-relative visual hints.

### Changed

- Updated the bundled learning and operation Skills to show learned controls, answer
  current-page capability questions visually, and highlight verified runtime targets.
- Ordinary learn or scan requests now stop after the basic page scan. Recursive safe
  interaction runs only for an explicit deep-learning or autonomous-exploration request.
- Scan verification reuses shared XPath prefixes, and scan/exploration workers continue
  recording status after an MCP client wait timeout without blocking status queries.
- Knowledge records no longer persist PIDs, window handles, or absolute screen rectangles.
  Normalized geometry is marked as a visual hint only; live overlays resolve current
  `LOCATION`, image-template, or OCR positions before drawing.

## [0.5.1] - 2026-08-12

### Added

- Added `get_ui_learning_readiness` for a fast, non-network preflight that reports
  learning configuration without exposing API credentials.

### Fixed

- Read vision settings dynamically for every MCP request so configuration changes are
  visible to an already-running current-version server.
- Stop the learning Skill immediately on configuration, authentication, network, timeout,
  or model failures instead of retrying the slower `full-uia` strategy.
- Clarified that Codex needs one restart for package, MCP registration, or Skill updates,
  but not a second restart for vision environment changes.

## [0.5.0] - 2026-08-12

### Added

- Added visual-first learning that asks one multimodal call for page regions and key
  controls, then maps visual targets to stable local UIA controls without a full tree walk.
- Added `learn_ui_command_effect`, `explore_ui_workflows`, and matching
  `easy_uiauto_ui learn-effect`, `explore`, and `interactions` commands.
- Added bounded recursive exploration of newly opened pages and dialogs with
  page/command deduplication and inner-to-outer state recovery.
- Added local before/after target and desktop snapshots, localized pixel differences,
  delayed stability checks, changed-control inspection, top-level popup/transient-window
  detection, action-property changes, success conditions, state IDs, and Escape recovery.
- Added multi-state control templates and runtime fallback through LOCATION, image,
  OCR, and opt-in remote AI vision.
- Added right-click and hover commands and effect learning. Scrolling and dragging remain
  intentionally excluded from automated exploration.
- Added virtual-desktop window capture for applications on secondary monitors and streaming
  completion parsing compatible with OpenAI SSE responses and empty usage frames.

### Changed

- Store interaction knowledge as Obsidian-compatible Markdown and PNG source files while
  keeping the JSON index disposable.
- Send only target-window before/after images and related popup crops for effect analysis;
  complete desktop snapshots stay local.
- Stop safe exploration on user interference or failed state recovery and never
  automatically execute external, destructive, or confirmation-required commands.
- Keep visual-first scanning to one remote request. An empty visual target list no longer
  triggers a full UIA traversal and second semantic-model request.

## [0.4.0] - 2026-08-12

### Added

- Added `run_ui_commands` and `easy_uiauto_ui batch` for ordered, structured
  same-page semantic UI command sequences.
- Added per-batch timing, completed-step, unique-control, and knowledge-write
  diagnostics.

### Changed

- Batch execution now loads knowledge once, shares one window screenshot across
  all unique-control checks, completes every preflight before the first action,
  and rebuilds the knowledge index once.
- Batch clicks skip UIAutomation cursor animation and default per-click waits;
  single-command execution keeps its existing interaction behavior.
- The bundled operation Skill now groups stable same-page workflows and splits
  batches at page navigation boundaries.

## [0.3.0] - 2026-08-12

### Added

- Added batched multimodal understanding of control meaning using the original page,
  numbered control overlays, UIA metadata, region context, and supported actions.
- Added semantic intent, descriptions, aliases, evidence, ambiguity, confidence, risk,
  confirmation requirements, and separate function-verification metadata to control knowledge.
- Added `teach_ui_control` and `easy_uiauto_ui teach` for human corrections that survive
  rescans without bypassing LOCATION or image verification.
- Added explicit confirmation for external or destructive semantic UI commands.

### Changed

- Require high-confidence or human-taught semantics in addition to locator/image validation
  before publishing executable UI commands.
- Configure pytest to import the working `src` tree so tests cannot silently exercise an
  older installed package.

## [0.2.0] - 2026-08-12

### Added

- Added an Obsidian-compatible application UI knowledge vault using Markdown/YAML and PNG files as the source of truth, with a disposable JSON search index.
- Added full-window UIA scanning, remote AI page/region segmentation, per-control image capture, stable page/region identities, and scan completeness reporting.
- Added LOCATION and unique image validation, automatic quarantine of stale or ambiguous controls, and rescan-based repair.
- Added generated application-specific UI CLI commands through `easy_uiauto_ui` and equivalent MCP tools.
- Added bundled `easy-uiauto-learning` and `easy-uiauto-operate` Codex skills with installation and update commands.

## [0.1.21] - 2026-08-11

### Added

- Added `--full-setup-codex` to install missing vision requirements and Tesseract, configure the global Codex MCP entry, and time deterministic UIA, OCR, and remote AI vision validation.
- Added synthetic-image OCR and multimodal diagnostics so deployment validation does not expose the current desktop.

## [0.1.20] - 2026-08-10

### Added

- Added `--quick-setup-codex` for a minimal remote-vision deployment with hidden API-key input, user-scoped environment persistence, idempotent MCP replacement, and no OCR or UI test overhead.

## [0.1.19] - 2026-08-10

### Changed

- Added installation checks, MCP smoke tests, source test commands, and OCR/AI vision diagnostics to `easy_uiauto --help`.

## [0.1.18] - 2026-08-10

### Changed

- Expanded `easy_uiauto --help` with LOCATION, recording, replay, batch, mode, visual fallback, and MCP client configuration workflows.

## [0.1.17] - 2026-08-10

### Added

- Let MCP and TCP `find_control` accept the canonical `LOCATION` object from recorded actions or coordinate inspection.
- Include a reusable canonical `LOCATION` in coordinate and control-capture results.

### Fixed

- Preserve `foundIndex` and `searchDepth` when converting captured XPath records.
- Keep legacy flat control lookup from failing when XPath is empty.
- Read `ControlType` correctly when disassembling a location.

## [0.1.16] - 2026-08-10

### Fixed

- Send an explicit HTTP User-Agent for remote vision API requests so channels that reject the Python default client can accept them.

## [0.1.15] - 2026-08-10

### Added

- Optional `mcp` extra that provides an MCP server directly from the `easy_uiauto` package.
- `easy_uiauto` and `easy_uiauto_service` command-line entry points with `--help` and `--version`.
- Batch action execution through the MCP `run_actions` tool and TCP client/service.
- MCP CLI regression tests and CI coverage for the `mcp` extra.
- Opt-in commands to install, inspect, and uninstall the MCP server in Codex and Claude Code.
- Visual fallback MCP tools for image templates, OCR text, and remote multimodal API location.

### Changed

- Moved MCP implementation to `easy_uiauto.mcp`; use `python -m easy_uiauto.mcp.server`.
- Made control-vector persistence opt-in through `EASY_UIAUTO_CONTROL_VECTOR_DB_DIR` instead of using a machine-specific path.
- Replaced product-specific examples with generic application and control names.
- Added the optional `vision` dependency group for OpenCV template matching and OCR.

## [0.1.0] - 2026-03-16

### Added

- Initial public release of `easy-uiauto`
- `Controller` class for mouse and keyboard control
- Control location using XPath-based positioning strategy
- Action recording with visual feedback (ScreenLineBox)
- Utility functions for control caching and window management
- Support for multiple UI frameworks (Win32, Qt)
- CI, release, and PyPI publishing automation

<!-- Maintainer: Poggi-Tang -->
