# Office Preview for Antigravity

**不用离开聊天，就能在右侧看 Excel、改 Word、给 PPT 和图片批注。**

一个面向 **Windows 版 Google Antigravity 桌面端**的非官方侧栏插件。
Agent 生成的文件，不用来回切换窗口：**打开 → 检查或修改 → 把意见带回对话。**

*An unofficial Windows sidebar for Google Antigravity. Preview and edit local Office files, annotate documents and images, then send reviewed feedback back to chat.*

**[快速安装](#quick-start) · [支持的格式](#formats) · [兼容性与限制](#compatibility)**

| 看文件 | 改内容 | 批量提意见 |
| --- | --- | --- |
| 在右侧打开表格、文档、幻灯片和图片；Word / PPT 可在「内容」和「原貌」之间切换。 | 在「内容」里改表格、文档或幻灯片的受支持内容，按 **Ctrl+S** 写回原文件。 | 图片可打点或框选，Word / PPT 可选文本或按页框选；先暂存几条，再一起加入聊天。**不会自动发送。** |

## 实际用起来是什么样？

| <img src="sidebar-review.png" width="350" alt="Antigravity 侧栏实拍：对示例图表选中两处，暂存两条批注，底部显示加入对话按钮"> | **例子：让 Agent 改一张趋势图** <br><br> **1.** 在右侧打开刚生成的图。 <br><br> **2.** 框住标题，写「标题补上统计年份」；再点一个数据点，写「标出第三季度两条曲线的差值」。 <br><br> **3.** 点「加入对话」，检查待发意见，再由你按发送。原图不会被涂改。 |
| :---: | :--- |

<a id="quick-start"></a>

## 快速安装

1. [下载源码 ZIP](https://github.com/williamsheng723-lab/antigravity-office-preview/archive/refs/heads/main.zip) 或克隆本仓库，解压或进入项目目录后在 Windows 上双击 [`install.bat`](install.bat)（需要 Python 3.10+）。
2. 在 Antigravity 右侧面板点击 **＋ → 插件 → 预览与标注**。
3. 选择会话文件、粘贴本地路径，或点「打开文件」。查看、编辑或添加标注。

**30 秒试用：** [下载行业跟踪示例表](https://raw.githubusercontent.com/williamsheng723-lab/antigravity-office-preview/main/examples/industry-tracker.xlsx)（虚构数据）。用侧栏打开副本，切换工作表，再试着改第一条备注并按 **Ctrl+S**。

**先试侧栏就够了，不需要安装 Prism。** 如想直接点聊天里的本地图片、Word 或 PPT 打开侧栏，再按下方说明启用「聊天直达」。

<a id="formats"></a>

## 支持的格式

| 格式 | 预览 | 编辑 | 说明 |
|---|---|---|---|
| PNG / JPEG / WebP / GIF / BMP / SVG / AVIF / ICO | ✅ | 只读标注 | 单点、框选、平移缩放和暂存清单 |
| `.xlsx` / `.xlsm` | ✅ | ✅ | 多 Sheet、**合并单元格（`colspan`/`rowspan`）**、公式标记 `fx` 与无缓存公式文本回退、前导零代码保护（如 `000652`）、零错位删行与大表分页「加载全部」；`.xlsm` 保留 VBA（`keep_vba=True`） |
| `.csv` / `.tsv` | ✅ | ✅ | 与表格同一套交互，保存保持原编码 |
| `.docx` | ✅ | ✅ | 正文段落、标题、**左侧大纲导航（H1–H4）**、**内嵌图表/图片直出**、**合并表格单元格**；支持 `<b>` 富文本预览与 **`Ctrl+B` 真加粗 run 级写回**，保留字体/字号 |
| `.pptx` | ✅ | ✅ | 幻灯片卡片流；支持**组合形状（GroupShape）内文本**、图片、表格与备注，保存时按段落保留各自字体/字号/颜色 |
| `.md` / `.markdown` | ✅ | ✅ | 源码 / 实时分屏 / 纯预览三模式；支持 **GFM 表格、列表、链接、分割线、本地相对路径图片** 与 `Tab` 缩进 |
| `.txt` | ✅ | ✅ | 全屏编辑器，保存时保持原编码 |

不支持的老二进制格式：`.xls`、`.doc`、`.ppt`。

<a id="compatibility"></a>

## 兼容性与限制

- **Windows + Antigravity 独立桌面版。** 批量暂存和待发评论在 2.41.1 验证；点击聊天图片直达在 2.41.3 + Obsidian Prism 1.0.8 验证。未验证 macOS、Linux 或 VS Code 版。
- **无桌面 Office 仍可用「内容」视图。** Word / PPT 的「原貌」转换分别需要本机 Word / PowerPoint；原貌只读，编辑须切回内容。
- **会写回原文件。** 建议先对副本试用。支持的编辑不是 Office 功能的完整替代；Excel 不提供公式重算。
- **只处理可信本地文件。** 侧栏服务只监听本机环回地址，不适合暴露给公网或用于不可信多用户环境。

## 使用说明

<details>
<summary>侧栏入口、批量标注与原貌预览</summary>

## 从哪里打开

- **聊天直达**启用后，单击聊天里的本地图片、Word（.docx）或 PPT（.pptx），即可在右侧打开「预览与标注」。图片默认可打点、框选。按住 Alt 再单击，交回客户端原有的打开方式。
- **原生功能**保留原有分工。聊天适配只处理上述格式的普通单击，不接管计划、代码审查、PDF、音视频、网页链接或上传编辑框。已有的文件预览关联保持不变。
- **备用入口**在右侧面板（已有标签时点「＋」）→「插件」→「预览与标注」。可点本次会话的缩略图，或粘贴本地路径。也可从侧面板「打开文件」选择文档。
- 图片没有可识别的本地路径、会话暂时没有可用的插件链接，或插件内有尚未暂存的标注或未保存的编辑时，点击会沿用客户端原有行为。先暂存标注或保存修改再切换文件。
- 列表只查当前会话目录、其 .user_uploaded 和 scratch 的直接子文件，按时间显示最近 120 个支持的文件。未列出的其他项目文件也能通过路径打开。

## 批量标注

1. 图片上单击打点或拖动框选。Word 和 PPT 在「内容」中划词，或点段落、表格、文本框后按底部「标注」。切到「原貌」可按实际页码框选。图片和页面可以用加减键缩放，点中间倍率切换大小，点「框选」切换到平移。
2. 输入意见后点「暂存标注」或按 Ctrl+Enter。Enter 换行。可继续标下一处、翻页或切换文件。点暂存后才会保留本条。
3. 点底部「暂存 N」查看同一会话的多条意见。点位置返回原处，点铅笔修改，删除后可以撤销最近一次删除。当前可见页的框选会显示局部预览。
4. 点「加入对话」将未加入的标注放到原生聊天框。确认聊天框显示的评论数量，再由你按发送。可用列表中的回转箭头把标注退回暂存。插件不调用直接发送接口。原生聊天框发送或移除后，仍打开的插件会收到移除通知。若关闭页面后错过通知，可在列表里退回相应条目再处理。
5. 单独浏览器、缺少宿主 SDK 或未绑定会话时，使用「复制全部」。这些标注按文件隔离。插件不接管原生弹窗的评论按钮。

草稿按会话存入本机 ~/.gemini/antigravity/sidecar_data/office-preview/data/reviews/，包含本地路径、文字、引用、页码和相对位置。局部缩略图仅在当前视图绘制。交给聊天框的内容包含文件引用、位置、引用文字及意见。图片标注不会把标记烧录到原文件。Ctrl+S 专用于写回文档编辑。若打开的原文件有变动，请先核对标注位置。

## Office 阅读与原貌

「内容」立即显示可编辑结构，支持搜索、窄屏目录和 PPT 跳页。「原貌」按需用本机 Microsoft Word 或 PowerPoint 只读打开临时副本并转成 PDF，由 PyMuPDF 分页显示。首次转换可能需要几十秒，之后复用最近两份文件的内存缓存。支持逐页浏览、输入页码、方向键、Ctrl+滚轮缩放与跨页标注。原貌不可直接编辑，切回「内容」再编辑。

仅对可信本地文件使用原貌功能。含宏、ActiveX、外链资源、带网络来源标记、超过 100 MB 或 Office 无法打开的文件可用内容视图。转换超时为 60 秒。PPT 隐藏页等导致页数不一致时使用内容视图，避免评错页。

</details>

## 可选设置

<details>
<summary>聊天直达、更新后恢复、手动安装与卸载</summary>

### 启用聊天直达（可选）

侧栏能独立使用。聊天直达还需要本机已有的 Obsidian Prism 工作台增强模块和 Node.js。只安装侧栏时，双击安装脚本不会修改 Prism。若要同时启用聊天直达，请在本仓库目录执行以下命令。

```powershell
.\install.ps1 -EnableChatPreview
```

已安装侧栏时，可在安装目录单独管理聊天直达。旧版用户更新侧栏后，执行一次 `install` 即可为已有适配开启自动检查。

```powershell
py -X utf8 chat_integration.py status    # 查看自动检查和磁盘适配状态
py -X utf8 chat_integration.py install   # 安装适配并开启自动检查
py -X utf8 chat_integration.py auto-off  # 只关闭自动检查，保留当前适配
py -X utf8 chat_integration.py remove    # 关闭自动检查并移除适配
```

首次安装或手动移除后重新加载 Prism 或重启 Antigravity。适配写入本机 Prism 的 `host-workbench-enhancer.js`，移除时只撤回适配代码。Antigravity 安装包、Windows 文件关联和发送快捷键均保持原样。

### 更新后自动检查与恢复

启用聊天直达后，保持 Antigravity 中的 `office-preview` 和 Prism 工作台增强开启即可。关闭应用期间发生的更新会在下次启动时检查。侧栏无需一直打开，也不需要 Windows 计划任务。

- **发现更新**　服务启动时检查一次，运行中每 10 秒查看 Antigravity 程序、Prism 版本和工作台模块等文件的变动。同版本重装也会触发检查。等文件稳定 4 秒、版本信息一致后再处理。
- **按需恢复**　适配完整时不改 Prism。整段适配被覆盖且当前接口仍兼容时，基于新版模块补回代码，经过 Node.js 语法检查、备份核对、写入前复查和原子替换，保留新版自身的改动。原文件备份在 `~/.gemini/antigravity/sidecar_data/office-preview/data/backups/`。
- **加载适配**　自动修复成功后，若识别到 Prism 安装版的更新检测机制，会更新其 `package.json` 的修改时间，文件内容不变。Prism 1.0.8 会在自身检测周期内（约一分钟）发现变化并请求重载。Git 源码版或缺少该机制时，修复在下次加载 Prism 时生效。
- **查看结果**　打开会话图库底部或文件右上角「⋯」，悬停查看版本、最近检查和恢复时间。状态也保存在上述 `data/` 下的 `chat-preview-status.json`。停用 Prism 或工作台增强后暂停恢复。文件占用时自动重试，遇到局部改动、缺少入口或语法不兼容则保留原件。

检查范围是磁盘上的适配与已知接口。若新版 Antigravity 改了聊天界面或点击行为，即使磁盘适配完整，直达也可能需要新的代码支持。这时仍可从「插件 → 预览与标注」使用会话图库。

### 手动

```powershell
# 1. 建目录（名字必须是 office-preview，只能是合法 hostname 字符）
mkdir "$env:USERPROFILE\.gemini\config\sidecars\office-preview" -Force

# 2. 放文件
Copy-Item server.py, office_core.py, layout.py, review_store.py, ui.html, review.css, review.js, chat-open.js, chat_integration.py, chat_watch.py "$env:USERPROFILE\.gemini\config\sidecars\office-preview\"

# 3. 装依赖
py -m pip install -r requirements.txt

# 4. 把 sidecar.example.json 复制成 sidecar.json，并改 "command" 为本机 python.exe 的绝对路径
```

### 卸载

```powershell
.\uninstall.ps1
```

卸载脚本会先移除已安装的聊天适配，再删除侧栏安装目录。若直接在安装目录中维护 Git 仓库，请先备份工作区。仅想恢复聊天点击行为时，单独执行 `chat_integration.py remove` 即可保留侧栏、仓库和草稿。

</details>

<details>
<summary>配置、实现、开发和安全说明</summary>

## 配置参考（`sidecar.json`）

| 字段 | 值 | 说明 |
|---|---|---|
| `command` | `C:/.../python.exe` | 必须是**绝对路径**，正斜杠。这是唯一必须改的字段 |
| `args` | `["-X", "utf8", "server.py"]` | `-X utf8` 保证中文路径和内容不乱码 |
| `restart_policy` | `always` | 服务崩了自动拉起 |
| `has_web_ui` | `true` | 声明这是带界面的 sidecar |
| `ui_config.views[].entrypoint` | `SIDECAR_UI_ENTRYPOINT_AUX_PANE` | 渲染到右侧边栏，而不是独立窗口 |
| `ui_config.views[].path` | `/` | 界面路由 |
| `ui_config.views[].file_extensions` | 见仓库内文件 | 决定哪些文件类型会触发这个面板 |

**注意**：`file_extensions` 里带点和不带点的两种写法都要列（例如 `".xlsx"` 和 `"xlsx"`），Antigravity 两种都可能传。

---

## 实现原理

```
Antigravity (standalone 2.x)
   └─ 读取 ~/.gemini/config/sidecars/<name>/sidecar.json
        └─ 按 command/args 拉起子进程
             └─ server.py：ThreadingHTTPServer 监听 127.0.0.1:8765
                  └─ 右侧边栏 iframe 打开 http://127.0.0.1:8765/
```

- **端口**：默认 8765，可用环境变量 `ANTIGRAVITY_SIDECAR_WEB_PORT` 覆盖。
- **HTTP 接口**：`GET /`（页面）、`GET /api/data`（加载文档）、`GET /api/stat`（外部变动检测）、`GET /api/local-asset`（Markdown 本地图片）、`POST /api/save`（含 `mtimeNs` 冲突检测写回）、`POST /api/action`（系统打开/定位），均支持 `X-Sidecar-Token` 请求头校验。
- **解析/保存**：`openpyxl`（表格）、`python-docx`（Word）、`python-pptx`（PPT）。Word 保存会基于原段落基础样式拆分为原生 `w:r` / `w:b` 节点；PPT 会按段落保留各自字体字号与颜色。
- **预览上限**：表格默认加载前 2000 行（大表可在界面右上角一键「加载全部」，保存仍为全量写回原文件）。

---

## 已知限制

- **表格合并单元格与公式**：15 MB 以下工作簿自动解析合并单元格，8 MB 以下自动透视公式；Excel 公式修改会替换为新值，仅静态展示结果不做公式重算引擎。
- **保存前冲突检测**：保存时会校验加载时的 `mtimeNs`，若文件已被外部或 Agent 更新会弹出 HTTP 409 冲突提示（可选强制覆盖或先刷新）。
- **只测过 Windows + Antigravity 2.0（standalone）**。原貌依赖 Windows 桌面 Office，VS Code 版未验证。

---

## 安全说明

当启动环境传入 `ANTIGRAVITY_SIDECAR_UI_TOKEN` 时，`PreviewHandler` 会严格校验 `X-Sidecar-Token` 请求头或 `token` 查询参数；在单独本地直接启动调试（未设该环境变量）时保持本地环回访问。

- 仅绑定 `127.0.0.1`，但仍可读写传入的本地路径（单人个人机适用，公共/不可信多用户环境勿用）。

---

## 开发与测试

```bash
python -X utf8 server.py     # 直接跑，浏览器开 http://127.0.0.1:8765/
py -m pytest -q   # UI 用例还需 Python Playwright、本机 Chrome 和 Antigravity SDK
```

改完代码后，重启 Antigravity 或在设置中关闭再开启 `office-preview` sidecar 即可加载新版本。

原貌、草稿与图库接口分别为 GET /api/layout、GET/POST /api/reviews、GET /api/conversation-files 和 GET /api/image。后端将纳秒时间戳按字符串返回，避免浏览器整数舍入。

模块结构：

| 文件 | 职责 |
|---|---|
| `office_core.py` | 路径/Token/冲突校验与 Excel/Word/PPT/Markdown 解析写回核心 |
| `ui.html` | 单页前端界面（表格、Word 大纲与富文本、PPT 卡片、GFM Markdown 分屏、深浅主题） |
| review.js / review.css | 标注、图库、缩放、窄屏布局与宿主待发评论 |
| layout.py | Office 只读转换、分页渲染与页面文字位置 |
| review_store.py | 草稿版本校验与原子保存 |
| chat-open.js / chat_integration.py | 选择本地附件、打开当前会话的侧栏、保护编辑状态，以及安装和移除 Prism 适配 |
| chat_watch.py | 随托管服务检查更新，按需恢复适配，提供只读状态 `GET /api/chat-status` |
| tests/test_chat_watch.py | 升级、同版本覆盖、并发写入、停用、接口变动和恢复测试 |
| tests/test_chat_open.py | 点击分流、修饰键回退、编辑保护和安装往返测试 |
| tests/test_review.py | 缩略图、会话隔离、跨标签页并发及浏览器交互 |
| `server.py` | `PreviewHandler` HTTP 路由与服务启动 |
| `tests/test_office_core.py` | 全格式解析/写回、冲突检测与 HTTP 鉴权自动化测试 |

---

## 更新与回退

修改前端文件后关闭预览标签再重开。后端代码变更需要重新加载 office-preview 服务。回退到早期版本时应同时还原该版本的文件扩展名清单，避免旧服务收到独立图片。草稿保存在项目目录之外，可留待重新启用新版时读取。

## 为什么不做成 VS Code 扩展

因为 Antigravity 的 sidecar 能拿到 **Auxiliary Pane** 这个原生入口，按文件类型自动接管预览，用户点一下 xlsx 就在右边出现表格 —— 这是扩展 API 做不到的。代价是只能装在 standalone 版上。

如果你要的是 VS Code 版 IDE，这条路走不通，得改用扩展 + `WebviewViewProvider`。

</details>

## 反馈与许可

如果这个侧栏帮你少切几次窗口，欢迎点右上角 **Star**。遇到打不开或保存不对，欢迎 [提 Issue](https://github.com/williamsheng723-lab/antigravity-office-preview/issues/new)，附 Antigravity 版本、文件类型和可公开的最小复现。

[MIT](LICENSE) © 2026 batty
