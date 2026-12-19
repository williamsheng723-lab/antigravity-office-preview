# Office Preview for Antigravity

**English** · [简体中文](README.zh-CN.md)

**Open Excel, Word, PowerPoint, and images without leaving your Antigravity chat.**

An unofficial sidebar for the standalone Google Antigravity desktop app on Windows. Open an agent-generated file on the right, edit supported content in place, or collect several annotations and add them to the conversation in one batch. Nothing is sent until you press Send.

[Quick start](#quick-start) · [Supported formats](#supported-formats) · [Compatibility](#compatibility)

## Quick start

1. Install Python 3.10 or later. [Download the source ZIP](https://github.com/williamsheng723-lab/antigravity-office-preview/archive/refs/heads/main.zip), extract it, and double-click [`install.bat`](install.bat). You can also clone this repository and run the script from the clone.
2. In Antigravity's right sidebar, select **+ → Plugins → Preview & Annotate** (「＋ → 插件 → 预览与标注」).
3. Pick a file from the conversation, paste a local file path, or choose **Open File** (「打开文件」).

Don't have a file handy? [Download a sample workbook](https://raw.githubusercontent.com/williamsheng723-lab/antigravity-office-preview/main/examples/industry-tracker.xlsx) with fictional data. Open a copy, switch sheets, edit a cell, and press **Ctrl+S**.

**Prism is not required to use the sidebar.** It is only needed for the optional click-to-open integration for chat attachments.

## Supported formats

| Files | What you can do |
| --- | --- |
| Excel `.xlsx`, `.xlsm`; `.csv`, `.tsv` | Preview and edit tables and worksheets. Excel supports merged cells and displays formulas; it does not recalculate them. |
| Word `.docx` | Read and edit supported text, navigate headings, and annotate text or rendered pages. |
| PowerPoint `.pptx` | Browse slides, edit supported text, and annotate text or rendered pages. |
| Images: PNG, JPEG, WebP, GIF, BMP, SVG, AVIF, ICO | Zoom, pan, and mark points or regions. Annotations do not alter the image file. |
| Markdown `.md`, `.markdown`; plain text `.txt` | Preview and edit Markdown or edit plain text. |

Legacy `.xls`, `.doc`, and `.ppt` files are not supported.

### Review and save

- **Edit:** Use the editable **Content** view (「内容」). **Ctrl+S** writes supported edits to the original file; try a copy first. The sidebar checks whether the file changed on disk before saving.
- **Review:** On images, mark a point or drag a box. For Word and PowerPoint, select text in **Content**, or mark a region in **Page View** (「原貌」). Stage each note, then use **Add to Conversation** (「加入对话」) to put the batch into the native chat composer. If the chat composer is not available, use **Copy All** (「复制全部」).

## Compatibility

- **Windows + standalone Antigravity desktop.** Batch annotations were verified on Antigravity 2.41.1; direct opening of chat images was verified on 2.41.3 with Obsidian Prism 1.0.8. macOS, Linux, and the VS Code extension are not verified.
- **Office is optional for Content view.** Read-only Page View requires desktop Microsoft Word or PowerPoint for the corresponding file type. Use it only with trusted local files.
- **Local files only.** The sidecar listens on loopback and can read or write selected local paths. Do not expose it to the internet or use it in an untrusted multi-user environment.

## Optional: open attachments directly from chat

Requires Node.js and an existing Obsidian Prism workbench integration. From the repository directory, run:

```powershell
.\install.ps1 -EnableChatPreview
```

Then reload Prism or restart Antigravity. This adds click-to-open for supported local images, Word documents, and PowerPoint files. **Alt+click** preserves the original behavior. This option modifies the local Prism workbench integration, not the Antigravity installation.

Run `py -X utf8 chat_integration.py remove` from the sidecar installation directory to undo only the chat integration, or run `.\uninstall.ps1` to remove the sidebar. See the [Simplified Chinese guide](README.zh-CN.md) for manual setup, update recovery, and development details.

## Feedback and license

If it saves you a few trips between windows, a star is appreciated. For bugs, [open an issue](https://github.com/williamsheng723-lab/antigravity-office-preview/issues/new) with your Antigravity version, file type, and a minimal example safe to share.

[MIT](LICENSE) © 2026 batty
