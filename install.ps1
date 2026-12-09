$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host "  Antigravity 右侧边栏全能文档预览与编辑器 - 自动安装脚本" -ForegroundColor Cyan
Write-Host "  支持: .xlsx / .xlsm / .csv / .tsv / .docx / .pptx / .md / .txt" -ForegroundColor Cyan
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
& $PythonExe -m pip install --quiet --disable-pip-version-check openpyxl python-docx python-pptx
if ($LASTEXITCODE -ne 0) {
    Write-Host "      正在使用国内镜像源重试安装依赖..." -ForegroundColor Yellow
    & $PythonExe -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple openpyxl python-docx python-pptx
}
Write-Host "      依赖库就绪！" -ForegroundColor Green

# 3. 创建目标 Sidecar 目录（注意：目录名必须为 office-preview 合法 hostname 字符）
$TargetDir = Join-Path $env:USERPROFILE ".gemini\config\sidecars\office-preview"
Write-Host "[3/4] 正在部署到: $TargetDir" -ForegroundColor Yellow
if (-not (Test-Path $TargetDir)) {
    New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
}

# 复制服务端与前端文件
foreach ($fileName in @("server.py", "office_core.py", "ui.html")) {
    Copy-Item -Path (Join-Path $ScriptDir $fileName) -Destination (Join-Path $TargetDir $fileName) -Force
}

# 4. 生成写入当前电脑真实 Python 路径的 sidecar.json
$SidecarConfig = [ordered]@{
    display_name = "Office & Document Editor"
    description = "在右侧边栏直接可视化预览并编辑保存 .xlsx、.csv、.tsv、.docx、.pptx、.md、.txt 文件（支持单元格双击/底部大框编辑、Word段落/表格修改、PPT幻灯片/备注修改、MD分屏实时编辑、Ctrl+B加粗与Ctrl+S无损保留原格式保存）。"
    command = $PythonExeNormalized
    args = @("-X", "utf8", "server.py")
    restart_policy = "always"
    has_web_ui = $true
    ui_config = [ordered]@{
        display_name = "全能文档预览与编辑"
        views = @(
            [ordered]@{
                entrypoint = "SIDECAR_UI_ENTRYPOINT_AUX_PANE"
                path = "/"
                title = "文档预览与编辑"
                file_extensions = @(
                    ".xlsx", "xlsx",
                    ".xlsm", "xlsm",
                    ".csv", "csv",
                    ".tsv", "tsv",
                    ".docx", "docx",
                    ".pptx", "pptx",
                    ".md", "md",
                    ".markdown", "markdown",
                    ".txt", "txt"
                )
            }
        )
    }
}

$JsonContent = $SidecarConfig | ConvertTo-Json -Depth 10
$SidecarJsonPath = Join-Path $TargetDir "sidecar.json"
[System.IO.File]::WriteAllText($SidecarJsonPath, $JsonContent, (New-Object System.Text.UTF8Encoding($false)))

Write-Host "[4/4] 配置文件已生成: $SidecarJsonPath" -ForegroundColor Green
Write-Host ""
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "  安装成功！Antigravity 会自动检测并启动该侧边栏服务。" -ForegroundColor Green
Write-Host "  现在直接在工作区点击 .xlsx/.docx/.pptx/.md/.txt 即可预览和编辑！" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Green
