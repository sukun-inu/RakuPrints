# GitHub のリポジトリの設定を、このリポジトリの CI が前提にしている形に揃える。何度流してもよい。
#
#   .\scripts\setup-github.ps1           # いまの設定との違いを見るだけ
#   .\scripts\setup-github.ps1 -Apply    # 変える（リポジトリの管理者だけができる）
#
# workflow のファイルだけでは効かないものを、ここにまとめてある（どれも Settings の画面からもできる）:
#
#   ルールセット            .github/rulesets/*.json。main は Merge gate が通らないと入れない。公開した版のタグと、版ごとの
#                          リリースブランチは、消せない・書き換えられない
#   Dependabot alerts      依存の脆弱性の知らせ（schedule の見張りと違い、放置していても止まらない）
#   security updates       その知らせに合わせた、更新のプルリクエスト
#   非公開の脆弱性報告     SECURITY.md の「報告のしかた」の窓口
#   自動マージ              Merge gate が通ったら入れる、を選べるようにする
#   変更できないリリース   公開したあとは、ファイルの差し替えもタグの付け替えもできない
#   environment「release」 更新の署名の鍵の置き場。公開のたびに、持ち主の承認を待つ（release-environment.ps1。鍵を入れる
#                          のは setup-signing.ps1）
#
# **マージしたブランチの自動削除は、入れない**（SYCS-Voldemort では入れてある）。こちらは版ごとのリリースブランチを残すため。

param([switch]$Apply)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $PSScriptRoot "release-environment.ps1")
$repo = gh repo view --json nameWithOwner --jq .nameWithOwner
if ($LASTEXITCODE -ne 0) { throw "gh could not find the repository (gh auth login)" }
Write-Host "repository: $repo$(if (-not $Apply) { '  (only showing; use -Apply to change)' })" -ForegroundColor Cyan

# 1 つの設定。いまの値を見て、違っていれば（-Apply のときだけ）変える。
function Set-One([string]$Name, [scriptblock]$IsSet, [scriptblock]$Change) {
    if (& $IsSet) { Write-Host "  ok       $Name"; return }
    if (-not $Apply) { Write-Host "  not set  $Name" -ForegroundColor Yellow; return }
    & $Change | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "could not change: $Name" }
    Write-Host "  changed  $Name" -ForegroundColor Green
}

# 「入っていなければ 404」の設定がある。失敗は「入っていない」と読む。
function Test-Api([string]$Path, [string]$Query = "") {
    # Windows PowerShell 5.1 は、外のコマンドがエラー出力に書いただけで、Stop のときは止まってしまう。
    $ErrorActionPreference = "Continue"
    $address = "repos/$repo/$Path".TrimEnd("/")
    if (-not $Query) {
        $null = gh api $address --silent 2>$null
        return ($LASTEXITCODE -eq 0)
    }
    $value = gh api $address --jq $Query 2>$null
    return ($LASTEXITCODE -eq 0 -and "$value" -eq "true")
}

Set-One "Dependabot alerts" { Test-Api "vulnerability-alerts" } { gh api -X PUT "repos/$repo/vulnerability-alerts" }
Set-One "Dependabot security updates" { Test-Api "automated-security-fixes" ".enabled" } `
    { gh api -X PUT "repos/$repo/automated-security-fixes" }
Set-One "private vulnerability reporting" { Test-Api "private-vulnerability-reporting" ".enabled" } `
    { gh api -X PUT "repos/$repo/private-vulnerability-reporting" }
Set-One "immutable releases" { Test-Api "immutable-releases" ".enabled" } { gh api -X PUT "repos/$repo/immutable-releases" }
Set-One "auto-merge allowed" { Test-Api "" ".allow_auto_merge" } { gh api -X PATCH "repos/$repo" -F allow_auto_merge=true }

Set-One "environment 'release' (approval by the owner, main and v* tags only)" {
    $script:problems = @(Get-ReleaseEnvironmentProblem $repo)
    $script:problems.Count -eq 0
} {
    $owner = gh api "users/$($repo.Split("/")[0])" --jq .id
    if ($LASTEXITCODE -ne 0) { return }
    $shape = @{
        wait_timer = 0
        # 持ち主が 1 人なので、自分で出したものを自分で承認する。狙いは「気づかないうちに公開されない」こと。
        prevent_self_review = $false
        can_admins_bypass = $false
        reviewers = @(@{ type = "User"; id = [long]$owner })
        # 「決めた名前のブランチとタグだけ」。名前は、下で足す。
        deployment_branch_policy = @{ protected_branches = $false; custom_branch_policies = $true }
    }
    $shape | ConvertTo-Json -Depth 5 | gh api -X PUT "repos/$repo/environments/release" --input -
    if ($LASTEXITCODE -ne 0) { return }
    # もうある名前を足すと 422 になるので、足りない分だけ。
    $policies = "repos/$repo/environments/release/deployment-branch-policies"
    $places = @(gh api $policies --jq ".branch_policies[].name")
    foreach ($place in @(@("main", "branch"), @("v*", "tag"))) {
        if ($places -contains $place[0]) { continue }
        gh api -X POST $policies -f "name=$($place[0])" -f "type=$($place[1])"
        if ($LASTEXITCODE -ne 0) { return }
    }
    # 鍵を守る設定なので、変わったことを読み直して確かめる。
    $left = @(Get-ReleaseEnvironmentProblem $repo)
    if ($left) { throw "the environment 'release' is still not safe for the signing key: $($left -join '; ')" }
}
if (-not $Apply) { $problems | ForEach-Object { Write-Host "             $_" } }

$existing = gh api "repos/$repo/rulesets" | ConvertFrom-Json
foreach ($file in Get-ChildItem (Join-Path $ProjectRoot ".github\rulesets") -Filter *.json) {
    $name = ([IO.File]::ReadAllText($file.FullName) | ConvertFrom-Json).name
    $current = $existing | Where-Object name -EQ $name
    # 間違えたタグを消すために一時的に止めて、戻し忘れることがある。
    Set-One "ruleset '$name'" { $current.enforcement -eq "active" } {
        if ($current) { gh api -X PUT "repos/$repo/rulesets/$($current.id)" --input $file.FullName }
        else { gh api -X POST "repos/$repo/rulesets" --input $file.FullName }
    }
}
if (-not $Apply) { Write-Host "Nothing was changed." }
