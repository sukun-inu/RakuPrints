# 更新の署名の鍵を作る。リポジトリの持ち主が、最初の 1 回だけ流す（鍵を取り替えるときも、これを使う）。
# PowerShell 7（pwsh）で動かす。
#
#   最初の 1 回          .\scripts\setup-signing.ps1 -NewSpare E:\rakuprint-spare.pem
#   いつもの鍵が漏れた   .\scripts\setup-signing.ps1 -NewSpare E:\rakuprint-spare-2.pem -PromoteSpare E:\rakuprint-spare.pem
#   予備の鍵を失くした   .\scripts\setup-signing.ps1 -NewSpare E:\rakuprint-spare-2.pem -KeepUsual
#
# 鍵は 2 本ある。
#
#   いつもの鍵   GitHub の environment「release」に、直接入れる（UPDATE_SIGNING_KEY）。ファイルにも画面にも出さない。
#                入れたあとは持ち主も読み出せず、使えるのは、持ち主が承認した release.yml の sign だけ
#   予備の鍵     -NewSpare のファイルに、パスフレーズ（流したときに聞かれる）で暗号化して書く。USB メモリーなど、ふだん
#                つながっていない場所にしまう。パスフレーズは、別の場所に控える
#
# 配ったアプリが信じるのは、その版に入っている公開鍵（app/update_keys.py）だけで、あとから変えられない。だから、
# いつもの鍵が漏れたら、配った先がもう信じている予備の鍵を「いつもの鍵」に上げ、新しい予備を作る。予備が無いと、
# 全員に、手で入れ直してもらうしかなくなる。
#
# どちらの鍵も、持っている人は、アプリを使っている全員のパソコンに、好きなものを入れられる。人に渡さない。
# 流したあとに何をするかは docs/RELEASE.ja.md の「署名の鍵」。

#Requires -Version 7

param(
    [Parameter(Mandatory)][string]$NewSpare,
    [string]$PromoteSpare,
    [switch]$KeepUsual,
    # ふだんは渡さない（渡さなければ、画面で聞く）。
    [securestring]$NewPassphrase,
    [securestring]$OldPassphrase
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$KeysFile = Join-Path $ProjectRoot "app\update_keys.py"
. (Join-Path $PSScriptRoot "release-environment.ps1")

function Resolve-Full([string]$Path) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }
function Get-Text([securestring]$Secret) { [Net.NetworkCredential]::new("", $Secret).Password }
function Get-Public([Security.Cryptography.RSA]$Rsa) { "0x" + [Convert]::ToHexString($Rsa.ExportParameters($false).Modulus) }

function Read-Spare([string]$Path, [string]$Passphrase) {
    $rsa = [Security.Cryptography.RSA]::Create()
    try { $rsa.ImportFromEncryptedPem([IO.File]::ReadAllText($Path), $Passphrase) }
    catch { throw "$Path could not be opened (wrong passphrase?)" }
    $rsa
}

# --- 何も変えないうちに、全部確かめる ---

$NewSpare = Resolve-Full $NewSpare
if (Test-Path -LiteralPath $NewSpare) { throw "$NewSpare already exists; choose another name" }
if (-not (Test-Path -LiteralPath (Split-Path -Parent $NewSpare))) { throw "there is no such folder for $NewSpare" }
# 場所の文字を見比べない。同じ場所でも、書き方がいくつもある（TARO~1 のような短い名前など）。
for ($folder = Split-Path -Parent $NewSpare; $folder; $folder = Split-Path -Parent $folder) {
    if (Test-Path -LiteralPath (Join-Path $folder ".git")) {
        throw "the spare key must not be inside a git repository (it could be committed): $NewSpare"
    }
}

$source = [IO.File]::ReadAllText($KeysFile)
# いつもの鍵、予備の鍵の順。
$known = @([regex]::Matches($source, "0x[0-9A-F]{256,}") | ForEach-Object Value)
if ($known.Count -eq 0 -and ($PromoteSpare -or $KeepUsual)) { throw "there are no keys yet; use only -NewSpare" }
if ($known.Count -gt 0 -and -not ($PromoteSpare -xor $KeepUsual)) {
    throw "app/update_keys.py already has keys. Use either -PromoteSpare or -KeepUsual (see the top of this script)"
}

if (-not $KeepUsual) {
    $repo = gh repo view --json nameWithOwner --jq .nameWithOwner
    if ($LASTEXITCODE -ne 0) { throw "gh could not find the repository (gh auth login)" }
    $problems = @(Get-ReleaseEnvironmentProblem $repo)
    if ($problems) {
        throw "the environment 'release' cannot protect the key yet: $($problems -join '; ').`nRun .\scripts\setup-github.ps1 -Apply first"
    }
    # リポジトリの秘密に同じ名前のものがあると、承認なしで、どのブランチの workflow からでも読める。
    $shared = @(gh secret list --repo $repo --json name --jq ".[].name")
    if ($LASTEXITCODE -ne 0) { throw "gh could not list the secrets of $repo" }
    if ($shared -contains "UPDATE_SIGNING_KEY") {
        throw "$repo has a repository secret UPDATE_SIGNING_KEY, which every workflow can read; delete it first"
    }
}

$usual = $null
if ($PromoteSpare) {
    if (-not $OldPassphrase) { $OldPassphrase = Read-Host "passphrase of $PromoteSpare" -AsSecureString }
    $usual = Read-Spare (Resolve-Full $PromoteSpare) (Get-Text $OldPassphrase)
    if ((Get-Public $usual) -ne $known[-1]) { throw "$PromoteSpare is not the spare key that app/update_keys.py knows" }
}

if (-not $NewPassphrase) {
    $NewPassphrase = Read-Host "new passphrase for $NewSpare" -AsSecureString
    $again = Read-Host "the same passphrase again" -AsSecureString
    if ((Get-Text $NewPassphrase) -cne (Get-Text $again)) { throw "the two passphrases are different; nothing was changed" }
}
$passphrase = Get-Text $NewPassphrase
if ($passphrase.Length -lt 12) { throw "the passphrase needs at least 12 characters; nothing was changed" }

# --- 作る ---

$spare = [Security.Cryptography.RSA]::Create(4096)
$how = [Security.Cryptography.PbeParameters]::new("Aes256Cbc", "SHA256", 600000)
[IO.File]::WriteAllText($NewSpare, $spare.ExportEncryptedPkcs8PrivateKeyPem($passphrase, $how) + "`n")
$sparePublic = Get-Public $spare
if ((Get-Public (Read-Spare $NewSpare $passphrase)) -ne $sparePublic) { throw "$NewSpare could not be read back" }

if ($KeepUsual) {
    $usualPublic = $known[0]
}
else {
    if (-not $usual) { $usual = [Security.Cryptography.RSA]::Create(4096) }
    $usual.ExportPkcs8PrivateKeyPem() | gh secret set UPDATE_SIGNING_KEY --repo $repo --env release
    if ($LASTEXITCODE -ne 0) {
        Remove-Item -LiteralPath $NewSpare
        throw "the key could not be stored on GitHub; nothing was changed"
    }
    $usualPublic = Get-Public $usual
}

$newline = if ($source.Contains("`r`n")) { "`r`n" } else { "`n" }
$head = $source.Substring(0, $source.IndexOf("PUBLIC_KEYS: "))
$lines = @(
    "PUBLIC_KEYS: tuple[int, ...] = ("
    "    # いつもの鍵（GitHub の environment「release」にある）。"
    "    $usualPublic,"
    "    # 予備の鍵（持ち主がしまってある）。"
    "    $sparePublic,"
    ")"
    ""
)
[IO.File]::WriteAllText($KeysFile, $head + ($lines -join $newline))

Write-Host "done" -ForegroundColor Green
if (-not $KeepUsual) { Write-Host "  usual key    $repo, environment release, UPDATE_SIGNING_KEY" }
Write-Host "  spare key    $NewSpare  (keep it offline, and its passphrase somewhere else)"
Write-Host "  public keys  app/update_keys.py  (commit this file)"
