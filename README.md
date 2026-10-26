# Antigravity Office Preview

**在 Google Antigravity 的右侧边栏直接预览并原位编辑 Word / Excel / PPT / Markdown —— 不用切出 IDE，也不用把整份文件塞进模型上下文。**

Antigravity 内置预览对 Office 文档基本无能为力（xlsx/docx/pptx 都是二进制包）。这个项目用 Antigravity 的 **sidecar** 机制，在 Auxiliary Pane（右侧边栏）里起一个本地 Web UI，把文档渲染成可读、可点的界面，并支持改完直接写回原文件、保留原格式。

---

## 支持格式与能力

| 格式 | 预览 | 编辑 | 说明 |
|---|---|---|---|
| `.xlsx` / `.xlsm` | ✅ | ✅ | 多 Sheet、合并单元格、列宽；双击单元格行内改，底部分屏大文本框改长文；`Ctrl+B` 包 `<b>`；`Ctrl+S` 写回。`.xlsm` 保存时保留 VBA（`keep_vba=True`） |
| `.csv` / `.tsv` | ✅ | ✅ | 与表格同一套交互 |
| `.docx` | ✅ | ✅ | 正文段落、标题、表格单元格点击即改；保存时做 **run 级文本替换**，不动字体/字号/加粗/颜色 |
| `.pptx` | ✅ | ✅ | 幻灯片卡片流；文本框、表格、备注直接改；保存保留原版式 |
| `.md` / `.markdown` | ✅ | ✅ | 源码 / 实时分屏 / 纯预览 三模式切换；`Ctrl+B` 加粗 |
| `.txt` | ✅ | ✅ | 全屏编辑器，保存时保持原编码 |

不支持的老二进制格式：`.xls`、`.doc`、`.ppt`。

---

## 安装

### 一键（Windows，推荐）

1. 下载或克隆本仓库。
2. 双击 `install.bat`。
3. 脚本自动完成四件事：
   - 探测本机 Python 3.10+ 解释器（扫描 `%LOCALAPPDATA%\Programs\Python\`、`C:\Python3xx\`，再退回 PATH 上的 `python`，并排除 Microsoft Store 的 `WindowsApps` 占位符）
   - 安装依赖 `openpyxl` / `python-docx` / `python-pptx`（失败自动走清华镜像重试）
   - 部署 `server.py` 到 `%USERPROFILE%\.gemini\config\sidecars\office-preview\`
   - 按本机真实 Python 路径生成 `sidecar.json`
4. 不需要重启 Antigravity。它会在几秒内发现并启动这个 sidecar。

### 手动

```powershell
# 1. 建目录（名字必须是 office-preview，只能是合法 hostname 字符）
mkdir "$env:USERPROFILE\.gemini\config\sidecars\office-preview" -Force

# 2. 放文件
copy server.py "$env:USERPROFILE\.gemini\config\sidecars\office-preview\"

# 3. 装依赖
pip install openpyxl python-docx python-pptx

# 4. 把 sidecar.example.json 复制成 sidecar.json，并改 "command" 为本机 python.exe 的绝对路径
```

### 卸载

```powershell
.\uninstall.ps1
```

直接删掉 `%USERPROFILE%\.gemini\config\sidecars\office-preview\` 即可，不涉及注册表、不留后台进程残留（sidecar 由 Antigravity 托管生命周期）。

---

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
- **HTTP 接口**：`GET /`（页面）、`GET /api/data?token=...`（加载文档）、`POST /api/save`（写回）、`POST /api/action`（模式切换等动作）。
- **解析/保存**：`openpyxl`（表格）、`python-docx`（Word）、`python-pptx`（PPT）。Word/PPT 的保存只替换文本节点，不复建 run，所以样式不丢。
- **预览上限**：表格/文本最多渲染 2000 行（大表只影响预览，保存仍是全量写回原文件）。

---

## 已知限制

- **表格预览读的是缓存值**：`load_workbook(data_only=True)`，显示 Excel 上次计算的结果。如果文件从未被 Excel 打开过，公式单元格可能是空的。
- **保存是直接覆盖原文件**，没有自动备份。建议把这个目录纳入 git，或者操作前自己留个副本。
- **只测过 Windows + Antigravity 2.0（standalone）**。服务本身是纯 Python、跨平台；但安装脚本是 PowerShell，且 sidecar 机制属于 standalone 版本，VS Code 版的 Antigravity IDE 未验证。
- **2000 行以上只预览不显示全部**，需要看全量请在底部大框里搜，或用脚本读。

---

## 安全说明（请务必读）

这个服务**没有任何鉴权**，只绑在 `127.0.0.1`，但它接受任意本地路径 —— `GET /api/data?path=...` 不限制目录，`POST /api/save` 可以覆盖任意文件。

也就是说：**同一台机器上的任何进程，都能通过 8765 端口读写你的任意文件。**

- 单人独占的个人机器 → 可以接受
- 多人共用机器、或上面跑着不信任的程序 → **不要装**
- 想收紧的话，可以给 `normalize_file_path()` 加一个根目录白名单，只允许工作区内的路径

---

## 开发

```bash
python -X utf8 server.py     # 直接跑，浏览器开 http://127.0.0.1:8765/
```

改完 `server.py` 后，重启 Antigravity 或让 sidecar 重启（`restart_policy: always` 只在崩溃时自动拉起，改代码不会热重载）。

`server.py` 是单文件、无框架、只依赖三个 Office 库，约 2200 行。结构：

| 区块 | 行数区间 | 职责 |
|---|---|---|
| 表格 | `parse_xlsx` / `parse_delimited` / `save_spreadsheet_edits` | Excel/CSV 读写 |
| Word | `parse_docx_file` / `save_docx_edits` | 段落、表格 |
| PPT | `parse_pptx_file` / `save_pptx_edits` | 幻灯片、文本框、备注 |
| 文本 | `parse_text_file` / `save_text_file` | md / txt，保持编码 |
| 前端 | `HTML_PAGE` | 全部 CSS/JS 内联在这一段字符串里 |
| 服务 | `PreviewHandler` / `main` | 路由与启动 |

---

## 为什么不做成 VS Code 扩展

因为 Antigravity 的 sidecar 能拿到 **Auxiliary Pane** 这个原生入口，按文件类型自动接管预览，用户点一下 xlsx 就在右边出现表格 —— 这是扩展 API 做不到的。代价是只能装在 standalone 版上。

如果你要的是 VS Code 版 IDE，这条路走不通，得改用扩展 + `WebviewViewProvider`。

---

## License

MIT © 2026 batty
