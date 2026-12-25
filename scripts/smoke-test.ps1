# 本物のインストーラーで入れて、動かして、消すところまでの確かめ。CI（.github/workflows/build.yml）が毎回回す。
#
#   新規       入れる → 版 → 自己診断 → ふつうに起動して閉じる → 印刷 → アンインストール
#   上書き更新 古い版を入れて設定を作る → 開いたままにする → 新しい版で上書き → 以下同じ（設定が残っていることも見る）
#
# **なぜ要るか。** テストはソースを動かす。使う人が動かすのは、固めた exe をインストーラーで入れたもので、部品の
# 入れ忘れ・古い版の残りかす・版のずれは、入れてみないと分からない。
#
# 手元で回すとき: このパソコンに RakuPrint が入っていると、上書きして消してしまうので、始めずに止まる。目印（AppId）を
# 変えて作ったインストーラーなら、入っているものと並べて試せる:
#   .\scripts\build.ps1 -AppId "{{RakuPrint-Local-Test}"
#   .\scripts\smoke-test.ps1 -Installer installer_output\RakuPrint_Setup_0.3.4.exe -ExpectedVersion 0.3.4 `
#       -AppId "{RakuPrint-Local-Test}" -InstallDir "$env:TEMP\rakuprint-test"
# 設定の置き場は、いつも一時フォルダーへ移して動かす（入っている RakuPrint の設定には触らない）。

param(
    [Parameter(Mandatory)][string]$Installer,
    [Parameter(Mandatory)][string]$ExpectedVersion,
    # 上書き更新を確かめるときの、古い版のインストーラー。
    [string]$UpgradeFrom = "",
    # 古い版を「すべてのユーザー」に入れておく（管理者の権限で動かすこと。GitHub のパソコンは、はじめからそう）。
    [switch]$ForEveryone,
    [string]$AppId = "{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}",
    [string]$InstallDir = "",
    # 渡すと、入れた exe で本当に印刷するテスト（e2e/）も回す。プリンターは scripts/ci/add-file-printer.ps1 が作る。
    [string]$E2EPython = ""
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$Work = Join-Path ([IO.Path]::GetTempPath()) ("rakuprint-smoke-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory $Work | Out-Null

function Step([string]$Text) { Write-Host "== $Text" -ForegroundColor Cyan }

function Assert([bool]$Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# 終わるまで待って終了コードを返す。固めた exe は、起動に失敗するとエラーの窓を出したまま止まるので、必ず時間を切る。
function Invoke-Program([string]$File, [string[]]$Arguments, [int]$TimeoutSeconds) {
    $process = Start-Process -FilePath $File -ArgumentList $Arguments -PassThru
    $null = $process.Handle   # 持っておかないと、終わったあとに ExitCode が読めない
    if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
        $process.Kill()
        throw "$(Split-Path -Leaf $File) did not finish within $TimeoutSeconds seconds"
    }
    return $process.ExitCode
}

function Get-InstalledEntry {
    "HKCU:", "HKLM:" | ForEach-Object {
        "$_\Software\Microsoft\Windows\CurrentVersion\Uninstall\${AppId}_is1"
        "$_\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\${AppId}_is1"
    } | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-ItemProperty -LiteralPath $_ } | Select-Object -First 1
}

# $For（/CURRENTUSER か /ALLUSERS）を言わなければ、前の版と同じ入れ方になる。ダブルクリックと、v0.3.3 の「今すぐ更新」も、
# 何も言わずに始める。
function Install([string]$Path, [string]$Version, [string]$For = "") {
    $log = Join-Path $Work "install-$Version.log"
    $arguments = @("/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/NOICONS", "/LOG=`"$log`"")
    if ($For) { $arguments += $For }
    if ($InstallDir) { $arguments += "/DIR=`"$InstallDir`"" }
    $code = Invoke-Program $Path $arguments 300
    if ($code -ne 0) {
        Get-Content $log -Tail 40 | Write-Host
        throw "the installer for $Version ended with exit code $code"
    }
    $entry = Get-InstalledEntry
    Assert ($null -ne $entry) "Windows does not list the app as installed"
    Assert ($entry.DisplayVersion -eq $Version) "Windows lists version $($entry.DisplayVersion), expected $Version"
    return (Join-Path $entry.InstallLocation "RakuPrint.exe")
}

function Open-App([string]$File) {
    $app = Start-Process -FilePath $File -PassThru
    $null = $app.Handle
    $deadline = (Get-Date).AddSeconds(90)
    do {
        Start-Sleep -Milliseconds 500
        $app.Refresh()
        Assert (-not $app.HasExited) "the app ended by itself (exit code $($app.ExitCode))"
        Assert ((Get-Date) -lt $deadline) "the app showed no window within 90 seconds"
    } until ($app.MainWindowHandle -ne 0)
    return $app
}

Assert ($null -eq (Get-InstalledEntry)) "RakuPrint is already installed on this PC; not touching it (see the top of this script)"
$Installer = (Resolve-Path -LiteralPath $Installer).Path

# ここから先に起動するアプリの、設定とログの置き場。
$env:LOCALAPPDATA = Join-Path $Work "LocalAppData"
$settings = Join-Path $env:LOCALAPPDATA "RakuPrint\config\user_settings.json"

if ($UpgradeFrom) {
    $old = (Resolve-Path -LiteralPath $UpgradeFrom).Path
    Assert ((Split-Path -Leaf $old) -match "_(\d+\.\d+\.\d+)\.exe$") "cannot read the version from $old"
    $mode = if ($ForEveryone) { "/ALLUSERS" } else { "/CURRENTUSER" }
    Step "Install the old version ($($Matches[1]), $mode), save settings and leave it open"
    $oldExe = Install $old $Matches[1] $mode
    New-Item -ItemType Directory (Split-Path -Parent $settings) | Out-Null
    # 言語は書かない。v0.1.0 は、"system" でないと、起動の途中で自分を呼び続ける（v0.1.2 で直っている）。
    [IO.File]::WriteAllText($settings, '{"copies": 7, "theme_mode": "dark", "update_check_enabled": false}')
    # 使う人は、開いたまま上書きする（会社のネットワークで「今すぐ更新」が通らず、ブラウザーで落としたときなど）。
    # 更新の確認は、上の設定で切ってある。つながらない先も教えておくのは、念のため。
    $env:HTTPS_PROXY = "http://127.0.0.1:9"
    $oldApp = Open-App $oldExe
    $env:HTTPS_PROXY = $null
    # 起動に失敗したときのエラーの窓も、窓には違いない。それを閉じただけで合格にしない。
    $title = $oldApp.MainWindowTitle
    Assert ($title -in "らーく印刷", "Raku Print") "the old version did not open normally; its window says: $title"
}

Step "Install $ExpectedVersion"
$exe = Install $Installer $ExpectedVersion
if ($UpgradeFrom) {
    Assert ($oldApp.WaitForExit(30000)) "the old version is still open"
    # 入れ方を取り違えると、前の版の横に、2 つ目が入る。
    Assert ($exe -eq $oldExe) "the new version went to $exe, but the old one is $oldExe"
    Write-Host "  the old version closed, and the new one took its place: $exe"
}
$productVersion = (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion.Trim()
Assert ($productVersion -eq $ExpectedVersion) "the exe says it is $productVersion, expected $ExpectedVersion"
# 中身は、この版のフォルダーだけ。前の版のものが残ると、更新のたびに 160 MB ずつ増える。
$folder = Split-Path -Parent $exe
$found = @(Get-ChildItem -LiteralPath $folder -Name | Where-Object { $_ -notlike "unins000.*" } | Sort-Object) -join ", "
Assert ($found -eq "app-$ExpectedVersion, RakuPrint.exe") "unexpected files in ${folder}: $found"

Step "Self-check of the installed exe"
$reportPath = Join-Path $Work "self-check.json"
$code = Invoke-Program $exe @("--self-check", "`"$reportPath`"") 180
Assert (Test-Path $reportPath) "the self-check wrote no report (exit code $code)"
$report = [IO.File]::ReadAllText($reportPath) | ConvertFrom-Json
foreach ($check in $report.checks.PSObject.Properties) {
    Write-Host ("  {0}: {1}  {2}" -f $check.Name, $(if ($check.Value.ok) { "ok" } else { "FAILED" }), $check.Value.detail)
    if (-not $check.Value.ok) { Write-Host $check.Value.trace }
}
Assert ($code -eq 0 -and $report.ok) "the self-check failed"
Assert $report.frozen "the self-check did not run in the packaged exe"
Assert ($report.version -eq $ExpectedVersion) "the app says it is $($report.version), expected $ExpectedVersion"

function Open-AndClose([int]$Seconds) {
    $app = Open-App $exe
    # 更新の確認（起動の 0.6 秒あと）などが動き出したあとも、生きていること。
    Start-Sleep -Seconds $Seconds
    $app.Refresh()
    Assert (-not $app.HasExited) "the app ended by itself after showing its window (exit code $($app.ExitCode))"
    Write-Host "  window: $($app.MainWindowTitle)"
    $null = $app.CloseMainWindow()
    if (-not $app.WaitForExit(30000)) { $app.Kill(); throw "the app did not close" }
    Assert ($app.ExitCode -eq 0) "the app closed with exit code $($app.ExitCode)"
}

Step "Start the app the way a user does, then close it"
# 更新の確認は、つながるのに何も答えない先へ向ける。
#   - 本物の GitHub に聞くと、もっと新しい版があるとき（古い系統の修正版を作っているとき）に、知らせの窓が開いて閉じられない
#   - 答えを待っている途中で閉じても、静かに終わること。v0.3.3 までは異常終了し、画面の無いプロセスが残ることがあった
$silent = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0)
$silent.Start()
$env:HTTPS_PROXY = "http://127.0.0.1:$($silent.LocalEndpoint.Port)"
try {
    Open-AndClose 5
    # 上書き更新のほうは、上で、更新の確認を切った設定を置いてある。
    $wanted = -not $UpgradeFrom
    Assert ($silent.Pending() -eq $wanted) "the app checked for updates: $($silent.Pending()), expected: $wanted"
}
finally {
    $env:HTTPS_PROXY = $null
    $silent.Stop()
}
if ($UpgradeFrom) {
    $kept = [IO.File]::ReadAllText($settings) | ConvertFrom-Json
    Assert ($kept.copies -eq 7 -and $kept.theme_mode -eq "dark") "the settings of the old version were lost"
    Write-Host "  the settings of the old version are still there"
}

if ($E2EPython) {
    Step "Print for real with the installed exe"
    $env:RAKUPRINT_EXE = $exe
    Push-Location $ProjectRoot
    try {
        & $E2EPython -m unittest e2e.test_real_printing -v
        Assert ($LASTEXITCODE -eq 0) "the printing tests failed"
    }
    finally { Pop-Location }
}

Step "Uninstall"
$code = Invoke-Program (Join-Path $folder "unins000.exe") @("/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART") 180
Assert ($code -eq 0) "the uninstaller ended with exit code $code"
# アンインストーラーは自分の写しを動かして先に終わるので、消え終わるまで待つ。
$deadline = (Get-Date).AddSeconds(60)
while ((Test-Path -LiteralPath $folder) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 500 }
if (Test-Path -LiteralPath $folder) {
    Get-ChildItem -LiteralPath $folder -Recurse | Select-Object -First 20 -ExpandProperty FullName | Write-Host
    throw "files were left behind in $folder"
}
Assert ($null -eq (Get-InstalledEntry)) "Windows still lists the app as installed"

Remove-Item -Recurse -Force -LiteralPath $Work -ErrorAction SilentlyContinue
Write-Host "All good: $ExpectedVersion$(if ($UpgradeFrom) { ' (upgrade)' })" -ForegroundColor Green
