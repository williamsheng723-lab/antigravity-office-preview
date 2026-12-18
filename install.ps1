param([switch]$EnableChatPreview)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  Antigravity 右侧边栏全能文档预览与编辑器 - 自动安装脚本" -ForegroundColor Cyan
Write-Host "  支持图片标注、Office 原貌及编辑: .xlsx / .xlsm / .csv / .tsv / .docx / .pptx / .md / .txt" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host ""

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# 1. 自动探测可用的 Python 3.10+ 解释器（适配 Administrator / xinba 等不同用户名）
$CandidatePaths = @(
    "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe",
    "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe",
    "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe",
    "$env:LOCALAPPDATA\Programs\Python\Python310\python.exe",
    "C:\Python313\python.exe",
    "C:\Python312\python.exe",
    "C:\Python311\python.exe"
)

$PythonExe = $null
foreach ($p in $CandidatePaths) {
    if (Test-Path $p) {
        $PythonExe = $p
        break
    }
}

if (-not $PythonExe) {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and ($cmd.Source -notmatch "WindowsApps")) {
        $PythonExe = $cmd.Source
    }
}

if (-not $PythonExe) {
    Write-Host "[错误] 未找到可用的 Python 3.10+ 解释器，请先安装 Python 3.11+。" -ForegroundColor Red
    exit 1
}

$PythonExeNormalized = $PythonExe.Replace("\", "/")
Write-Host "[1/4] 检测到 Python 解释器: $PythonExeNormalized" -ForegroundColor Green

# 2. 检查并安装必要依赖库: openpyxl, python-docx, python-pptx
Write-Host "[2/4] 检查并安装依赖库 (openpyxl, python-docx, python-pptx)..." -ForegroundColor Yellow
& $PythonExe -m pip install --quiet --disable-pip-version-check -r (Join-Path $ScriptDir "requirements.txt")
if ($LASTEXITCODE -ne 0) {
    Write-Host "      正在使用国内镜像源重试安装依赖..." -ForegroundColor Yellow
    & $PythonExe -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple -r (Join-Path $ScriptDir "requirements.txt")
}
if ($LASTEXITCODE -ne 0) { throw "依赖安装失败，请检查 Python 环境" }
Write-Host "      依赖库就绪！" -ForegroundColor Green

# 3. 创建目标 Sidecar 目录（注意：目录名必须为 office-preview 合法 hostname 字符）
$TargetDir = Join-Path $env:USERPROFILE ".gemini\config\sidecars\office-preview"
Write-Host "[3/4] 正在部署到: $TargetDir" -ForegroundColor Yellow
if (-not (Test-Path $TargetDir)) {
    New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
}

# 复制服务端与前端文件
foreach ($fileName in @("office_core.py", "layout.py", "review_store.py", "review.js", "review.css", "chat-open.js", "chat_integration.py", "chat_watch.py", "ui.html", "server.py")) {
    if ($ScriptDir -ne $TargetDir) {
        Copy-Item -LiteralPath (Join-Path $ScriptDir $fileName) -Destination (Join-Path $TargetDir $fileName) -Force
    }
}

# 4. 生成写入当前电脑真实 Python 路径的 sidecar.json
$SidecarConfig = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $ScriptDir "sidecar.example.json") | ConvertFrom-Json
$SidecarConfig.command = $PythonExeNormalized

$JsonContent = $SidecarConfig | ConvertTo-Json -Depth 10
$SidecarJsonPath = Join-Path $TargetDir "sidecar.json"
[System.IO.File]::WriteAllText($SidecarJsonPath, $JsonContent, (New-Object System.Text.UTF8Encoding($false)))

Write-Host "[4/4] 配置文件已生成: $SidecarJsonPath" -ForegroundColor Green
if ($EnableChatPreview) {
    & $PythonExe -X utf8 (Join-Path $TargetDir "chat_integration.py") install
    if ($LASTEXITCODE -ne 0) { throw "侧栏已安装，聊天直达未启用，请检查 Node.js 与 Obsidian Prism 版本。" }
    Write-Host "已启用聊天直达和更新后自动检查。首次安装请重新加载 Obsidian Prism。" -ForegroundColor Green
}
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "  安装成功！Antigravity 会自动检测并启动该侧边栏服务。" -ForegroundColor Green
Write-Host "  现在直接在工作区点击 .xlsx/.docx/.pptx/.md/.txt 即可预览和编辑！" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Green
