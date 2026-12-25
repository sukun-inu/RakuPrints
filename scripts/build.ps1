# RakuPrint のビルド。手元でも CI（.github/workflows/build.yml）でも、これだけを使う。
#
#   .\scripts\build.ps1                  # exe とインストーラー
#   .\scripts\build.ps1 -SkipInstaller   # exe だけ
#
# できるもの:
#   dist\RakuPrint\RakuPrint.exe
#   installer_output\RakuPrint_Setup_<版>.exe
#   installer_output\SHA256SUMS.txt
#   installer_output\RakuPrint_<版>.sbom.cdx.json   （入っている部品の一覧）
#
# 版は app/version.py だけに書く（exe もインストーラーも、そこから決まる）。
# 公開は GitHub Actions が行う（docs/RELEASE.ja.md）。手元で作ったものを、手でリリースに置かない。

param(
    [switch]$SkipInstaller,
    [string]$Python = "",
    # 手元で試し入れするときだけ使う（scripts/smoke-test.ps1 の説明）。
    [string]$AppId = ""
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot

# 外のコマンドは、失敗しても PowerShell では止まらない。終了コードを必ず見る。
function Invoke-Checked([string]$What, [scriptblock]$Command) {
    & $Command
    if ($LASTEXITCODE -ne 0) { throw "$What failed (exit code $LASTEXITCODE)" }
}

Push-Location $ProjectRoot
try {
    if (-not $Python) { $Python = Join-Path $ProjectRoot ".venv\Scripts\python.exe" }
    if (-not (Get-Command $Python -ErrorAction SilentlyContinue)) { throw "Python not found: $Python" }

    Write-Host "[1/3] Cleaning the previous build" -ForegroundColor Cyan
    foreach ($folder in "dist", "build") {
        if (Test-Path $folder) { Remove-Item -Recurse -Force $folder }
    }

    Write-Host "[2/3] Building the exe with PyInstaller" -ForegroundColor Cyan
    Invoke-Checked "PyInstaller" { & $Python -m PyInstaller "RakuPrint.spec" --noconfirm }
    # 部品の新しい版が連れてきたものを、ライセンスを見ないまま配らない（licenses/parts.toml）。
    Invoke-Checked "Checking what is inside" { & $Python -m tools.licenses check "dist\RakuPrint" }

    if ($SkipInstaller) {
        Write-Host "[3/3] Skipping the installer (-SkipInstaller)" -ForegroundColor Yellow
        return
    }

    Write-Host "[3/3] Building the installer with Inno Setup" -ForegroundColor Cyan
    # 使う版は scripts/ci/install-inno-setup.ps1 に書いてある。6 では作れない（installer.iss が止める）。
    $iscc = $env:ProgramFiles, ${env:ProgramFiles(x86)}, "$env:LOCALAPPDATA\Programs" |
        ForEach-Object { "$_\Inno Setup 7\ISCC.exe" } | Where-Object { Test-Path $_ } | Select-Object -First 1
    # 以前は、見つからなければ黙って飛ばしていた（インストーラーの無いまま「完了」と出る）。
    if (-not $iscc) { throw "Inno Setup 7 not found (https://jrsoftware.org/isdl.php). Use -SkipInstaller to build only the exe." }
    $options = @("--quiet-progress")
    if ($AppId) { $options += "-DMyAppId=$AppId" }
    Invoke-Checked "Inno Setup" { & $iscc @options "installer.iss" }

    # チェックサムと部品の一覧は Python で書く。Windows PowerShell の Out-File は BOM を付けるので使わない
    # （v0.3.2 で、配ったアプリの更新が止まった。app/update_assets.py の説明）。
    Invoke-Checked "Writing the release files" { & $Python -m tools.release assets "installer_output" }
}
finally {
    Pop-Location
}
