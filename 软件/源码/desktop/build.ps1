# Build the portable DataForge desktop application (one-folder).
# Usage: powershell -ExecutionPolicy Bypass -File desktop\build.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$project = Split-Path -Parent (Split-Path -Parent $root)
Set-Location $root

$python = if ($env:PYTHON) { $env:PYTHON } else { "python" }
& $python -c "import PyInstaller, webview; print('PyInstaller', PyInstaller.__version__); print('pywebview', webview.__version__ if hasattr(webview, '__version__') else 'ok')"

$buildDir = Join-Path $root "build\pyinstaller"
$distDir = Join-Path $root "dist"
New-Item -ItemType Directory -Force -Path $buildDir, $distDir | Out-Null

$pyArgs = @(
  "--noconfirm", "--clean", "--windowed", "--onedir",
  "--name", "DataForge",
  "--icon", (Join-Path $root "desktop\dataforge.ico"),
  "--distpath", $distDir,
  "--workpath", $buildDir,
  "--specpath", $buildDir,
  "--paths", $root,
  "--paths", (Join-Path $root "desktop"),
  "--add-data", "$root\app;app",
  "--add-data", "$project\数据\样例数据;数据\样例数据",
  "--add-data", "$root\README.md;.",
  "--add-data", "$project\skills;skills",
  "--collect-all", "webview",
  "--collect-all", "clr_loader",
  "--collect-all", "pythonnet",
  "--hidden-import", "webview.platforms.edgechromium",
  "--hidden-import", "webview.platforms.winforms",
  "--hidden-import", "addin_server",
  (Join-Path $root "desktop\launcher.py")
)

& $python -m PyInstaller @pyArgs
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed with exit code $LASTEXITCODE" }

$portable = Join-Path $distDir "DataForge-portable.zip"
if (Test-Path $portable) { Remove-Item $portable -Force }
Compress-Archive -Path (Join-Path $distDir "DataForge\*") -DestinationPath $portable -CompressionLevel Optimal
$releaseDir = Join-Path $project "软件\安装包"
New-Item -ItemType Directory -Force -Path $releaseDir | Out-Null
Copy-Item $portable $releaseDir -Force
Get-Item (Join-Path $distDir "DataForge\DataForge.exe"), $portable |
  Select-Object FullName, Length, LastWriteTime
