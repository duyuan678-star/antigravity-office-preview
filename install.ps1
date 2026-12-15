$ErrorActionPreference = "Stop"

Write-Host "==========================================" -ForegroundColor Cyan
Write-Host "  Office Preview Plugin Installer (Windows)" -ForegroundColor Cyan
Write-Host "==========================================" -ForegroundColor Cyan
Write-Host ""

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$DestRoot = Join-Path $env:USERPROFILE ".gemini\config\plugins"
$DestPlugin = Join-Path $DestRoot "office-preview"

$RequiredItems = @("plugin.json", "mcp_config.json", "requirements.txt", "assets", "server", "skills", "ui")
foreach ($item in $RequiredItems) {
    if (-not (Test-Path (Join-Path $ScriptDir $item))) {
        Write-Host "[ERROR] Missing plugin file or directory: $item" -ForegroundColor Red
        exit 1
    }
}

function Resolve-Python310 {
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($cmd in @("python", "python3")) {
        $found = Get-Command $cmd -ErrorAction SilentlyContinue
        if ($found) { $candidates.Add($found.Source) }
    }
    $pyLauncher = Get-Command "py" -ErrorAction SilentlyContinue
    if ($pyLauncher) { $candidates.Add("py:-3") }

    $globPaths = @(
        "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe",
        "$env:USERPROFILE\miniconda3\python.exe",
        "$env:USERPROFILE\anaconda3\python.exe",
        "$env:LOCALAPPDATA\miniconda3\python.exe",
        "$env:LOCALAPPDATA\anaconda3\python.exe",
        "C:\ProgramData\miniconda3\python.exe",
        "C:\ProgramData\anaconda3\python.exe"
    )
    foreach ($g in $globPaths) {
        Get-Item $g -ErrorAction SilentlyContinue | ForEach-Object { $candidates.Add($_.FullName) }
    }

    foreach ($cand in $candidates) {
        try {
            if ($cand -eq "py:-3") {
                $exe = & py -3 -c "import sys; assert sys.version_info >= (3, 10); print(sys.executable)" 2>$null
            } else {
                $exe = & $cand -c "import sys; assert sys.version_info >= (3, 10); print(sys.executable)" 2>$null
            }
            if ($LASTEXITCODE -eq 0 -and $exe) {
                $trimmed = ($exe | Select-Object -First 1).Trim()
                if (Test-Path $trimmed) { return $trimmed }
            }
        } catch {
            continue
        }
    }
    return $null
}

Write-Host "[1/3] Detecting Python 3.10+..."
$PythonExe = Resolve-Python310
if (-not $PythonExe) {
    Write-Host "[ERROR] Python 3.10+ not found. Please install Python 3.10+ from https://www.python.org/downloads/ and try again." -ForegroundColor Red
    exit 1
}
Write-Host "      Found Python: $PythonExe" -ForegroundColor Green

Write-Host "[2/3] Installing Python dependencies (mcp, PyMuPDF, pywin32)..."
$ReqFile = Join-Path $ScriptDir "requirements.txt"
& $PythonExe -m pip install -r $ReqFile
if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] pip install failed. Check your network or pip mirror and retry." -ForegroundColor Red
    exit 1
}

Write-Host "[3/3] Installing plugin into $DestPlugin ..."
New-Item -ItemType Directory -Force -Path $DestRoot | Out-Null
if (Test-Path $DestPlugin) {
    Remove-Item -Path $DestPlugin -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $DestPlugin | Out-Null

foreach ($item in @("plugin.json", "requirements.txt", "README.md", "README.zh-CN.md", "LICENSE", "assets", "server", "skills")) {
    $src = Join-Path $ScriptDir $item
    if (Test-Path $src) {
        Copy-Item -Path $src -Destination (Join-Path $DestPlugin $item) -Recurse -Force
    }
}

$UiDest = Join-Path $DestPlugin "ui"
New-Item -ItemType Directory -Force -Path $UiDest | Out-Null
Copy-Item -Path (Join-Path $ScriptDir "ui\dist") -Destination (Join-Path $UiDest "dist") -Recurse -Force

$McpConfigPath = Join-Path $DestPlugin "mcp_config.json"
$McpObj = @{
    mcpServers = @{
        office_preview = @{
            command = $PythonExe
            args = @('${PLUGIN_ROOT}/server/main.py', '--data-dir', '${PLUGIN_DATA}')
            env = @{
                PYTHONUTF8 = "1"
                PYTHONIOENCODING = "utf-8"
            }
        }
    }
}
$JsonText = $McpObj | ConvertTo-Json -Depth 5
[System.IO.File]::WriteAllText($McpConfigPath, $JsonText, [System.Text.UTF8Encoding]::new($false))

Write-Host ""
Write-Host "==========================================" -ForegroundColor Green
Write-Host "  Installation complete!" -ForegroundColor Green
Write-Host "==========================================" -ForegroundColor Green
Write-Host "Installed to: $DestPlugin"
Write-Host ""
Write-Host "Next steps:"
Write-Host "  1. Open Antigravity -> Customizations -> Installed -> Office Preview"
Write-Host "  2. If Antigravity was already running, click Restart on the MCP server"
Write-Host "  3. Click any .pptx / .docx link or open Office Preview from the side pane +"
Write-Host ""
