# インストーラーを作る道具（Inno Setup）を、CI の runner に入れる。手元では、同じ版を公式のページから入れる。
#
# **runner に入っているものは使わない。** イメージの更新で、知らないうちに版が変わる（インストーラーの動きも変わる）。
# ここに書いた版と SHA-256 のものだけを、公式のリリースから落として使う。
#
# 上げるとき: $Version と $Sha256 を、次の 2 つで分かる値にする。インストーラーの動きは CI の smoke が確かめる。
# 新しい版が出たことは、毎日の見張り（.github/workflows/watch.yml）が知らせる。
#   gh api repos/jrsoftware/issrc/releases/latest --jq .tag_name
#   gh api repos/jrsoftware/issrc/releases/latest --jq '.assets[] | [.name, .digest] | @tsv'   （-x64.exe の行の、sha256: のあと）

$ErrorActionPreference = "Stop"
$Version = "7.1.1"
$Sha256 = "8a5a6711c3766a6e5fb74f280ba0e3551e719ce94538d901fdbd1f8f9920b3f0"

$tag = "is-" + $Version.Replace(".", "_")
$url = "https://github.com/jrsoftware/issrc/releases/download/$tag/innosetup-$Version-x64.exe"
$file = Join-Path ([IO.Path]::GetTempPath()) "innosetup-$Version-x64.exe"

$ProgressPreference = "SilentlyContinue"   # 進み具合の表示があると、何十倍も遅くなる
Invoke-WebRequest -Uri $url -OutFile $file -MaximumRetryCount 5 -RetryIntervalSec 5
$actual = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
if ($actual -ne $Sha256) { throw "$url has the SHA-256 $actual, expected $Sha256" }

$process = Start-Process $file "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/SP-", "/ALLUSERS" -PassThru -Wait
if ($process.ExitCode -ne 0) { throw "the Inno Setup installer ended with exit code $($process.ExitCode)" }

$iscc = "$env:ProgramFiles\Inno Setup 7\ISCC.exe"
$installed = & $iscc --version
if ($LASTEXITCODE -ne 0 -or "$installed" -notmatch [regex]::Escape($Version)) { throw "unexpected version: $installed" }
Write-Host "Inno Setup $installed"
