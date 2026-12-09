# Antigravity Office Preview

**在 Google Antigravity 的右侧边栏直接预览并原位编辑 Word / Excel / PPT / Markdown —— 不用切出 IDE，也不用把整份文件塞进模型上下文。**

Antigravity 内置预览对 Office 文档基本无能为力（xlsx/docx/pptx 都是二进制包）。这个项目用 Antigravity 的 **sidecar** 机制，在 Auxiliary Pane（右侧边栏）里起一个本地 Web UI，把文档渲染成可读、可点的界面，并支持改完直接写回原文件、保留原格式。

---

## 支持格式与能力

| 格式 | 预览 | 编辑 | 说明 |
|---|---|---|---|
| `.xlsx` / `.xlsm` | ✅ | ✅ | 多 Sheet、**合并单元格（`colspan`/`rowspan`）**、公式标记 `fx` 与无缓存公式文本回退、前导零代码保护（如 `000652`）、零错位删行与大表分页「加载全部」；`.xlsm` 保留 VBA（`keep_vba=True`） |
| `.csv` / `.tsv` | ✅ | ✅ | 与表格同一套交互，保存保持原编码 |
| `.docx` | ✅ | ✅ | 正文段落、标题、**左侧大纲导航（H1–H4）**、**内嵌图表/图片直出**、**合并表格单元格**；支持 `<b>` 富文本预览与 **`Ctrl+B` 真加粗 run 级写回**，保留字体/字号 |
| `.pptx` | ✅ | ✅ | 幻灯片卡片流；支持**组合形状（GroupShape）内文本**、图片、表格与备注，保存时按段落保留各自字体/字号/颜色 |
| `.md` / `.markdown` | ✅ | ✅ | 源码 / 实时分屏 / 纯预览三模式；支持 **GFM 表格、列表、链接、分割线、本地相对路径图片** 与 `Tab` 缩进 |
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
   - 部署 `server.py`、`office_core.py`、`ui.html` 到 `%USERPROFILE%\.gemini\config\sidecars\office-preview\`
   - 按本机真实 Python 路径生成 `sidecar.json`
4. 不需要重启 Antigravity。它会在几秒内发现并启动这个 sidecar。

### 手动

```powershell
# 1. 建目录（名字必须是 office-preview，只能是合法 hostname 字符）
mkdir "$env:USERPROFILE\.gemini\config\sidecars\office-preview" -Force

# 2. 放文件
copy server.py, office_core.py, ui.html "$env:USERPROFILE\.gemini\config\sidecars\office-preview\"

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
- **HTTP 接口**：`GET /`（页面）、`GET /api/data`（加载文档）、`GET /api/stat`（外部变动检测）、`GET /api/local-asset`（Markdown 本地图片）、`POST /api/save`（含 `mtimeNs` 冲突检测写回）、`POST /api/action`（系统打开/定位），均支持 `X-Sidecar-Token` 请求头校验。
- **解析/保存**：`openpyxl`（表格）、`python-docx`（Word）、`python-pptx`（PPT）。Word 保存会基于原段落基础样式拆分为原生 `w:r` / `w:b` 节点；PPT 会按段落保留各自字体字号与颜色。
- **预览上限**：表格默认加载前 2000 行（大表可在界面右上角一键「加载全部」，保存仍为全量写回原文件）。

---

## 已知限制

- **表格合并单元格与公式**：15 MB 以下工作簿自动解析合并单元格，8 MB 以下自动透视公式；Excel 公式修改会替换为新值，仅静态展示结果不做公式重算引擎。
- **保存前冲突检测**：保存时会校验加载时的 `mtimeNs`，若文件已被外部或 Agent 更新会弹出 HTTP 409 冲突提示（可选强制覆盖或先刷新）。
- **只测过 Windows + Antigravity 2.0（standalone）**。服务本身是纯 Python、跨平台；但安装脚本是 PowerShell，且 sidecar 机制属于 standalone 版本，VS Code 版未验证。

---

## 安全说明

当启动环境传入 `ANTIGRAVITY_SIDECAR_UI_TOKEN` 时，`PreviewHandler` 会严格校验 `X-Sidecar-Token` 请求头或 `token` 查询参数；在单独本地直接启动调试（未设该环境变量）时保持本地环回访问。

- 仅绑定 `127.0.0.1`，但仍可读写传入的本地路径（单人个人机适用，公共/不可信多用户环境勿用）。

---

## 开发与测试

```bash
python -X utf8 server.py     # 直接跑，浏览器开 http://127.0.0.1:8765/
pytest tests/test_office_core.py -v
```

改完代码后，重启 Antigravity 或在设置中关闭再开启 `office-preview` sidecar 即可加载新版本。

模块结构：

| 文件 | 职责 |
|---|---|
| `office_core.py` | 路径/Token/冲突校验与 Excel/Word/PPT/Markdown 解析写回核心 |
| `ui.html` | 单页前端界面（表格、Word 大纲与富文本、PPT 卡片、GFM Markdown 分屏、深浅主题） |
| `server.py` | `PreviewHandler` HTTP 路由与服务启动 |
| `tests/test_office_core.py` | 全格式解析/写回、冲突检测与 HTTP 鉴权自动化测试 |

---

## 为什么不做成 VS Code 扩展

因为 Antigravity 的 sidecar 能拿到 **Auxiliary Pane** 这个原生入口，按文件类型自动接管预览，用户点一下 xlsx 就在右边出现表格 —— 这是扩展 API 做不到的。代价是只能装在 standalone 版上。

如果你要的是 VS Code 版 IDE，这条路走不通，得改用扩展 + `WebviewViewProvider`。

---

## License

MIT © 2026 batty
