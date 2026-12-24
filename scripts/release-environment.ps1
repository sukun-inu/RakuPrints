# 更新の署名の鍵を置く場所（GitHub の environment「release」）が、鍵を守れる形になっているか。
# setup-github.ps1 が形をそろえ、setup-signing.ps1 は、そろっていなければ鍵を入れない。
#
# 鍵を持つ人は、アプリを使っている全員のパソコンに、好きなものを入れられる。だから、次の 3 つがそろっていること:
#
#   持ち主の承認            「公開してよい」と持ち主が押すまで、鍵を使うジョブは動かない。これが無いと、push できる人
#                           （や、盗まれた push の権限）が、workflow を書き換えて鍵を持ち出せる
#   承認を飛ばせないこと    GitHub の初めの設定では、管理者は承認を待たずに進められる
#   main とタグ v* だけ     ほかのブランチの workflow からは、承認を求めることもできない

function Get-ReleaseEnvironmentProblem([string]$Repo) {
    # Windows PowerShell 5.1 は、外のコマンドがエラー出力に書いただけで、Stop のときは止まってしまう。
    $ErrorActionPreference = "Continue"
    $found = gh api "repos/$Repo/environments/release" 2>$null
    if ($LASTEXITCODE -ne 0) { return "there is no environment 'release'" }
    $environment = "$found" | ConvertFrom-Json
    $reviewers = @($environment.protection_rules | Where-Object type -EQ "required_reviewers" |
        ForEach-Object { $_.reviewers } | ForEach-Object { $_.reviewer.login })
    if ($reviewers -notcontains $Repo.Split("/")[0]) { "it does not wait for the approval of the owner" }
    if ($environment.can_admins_bypass -ne $false) { "administrators can skip the approval" }
    $places = @(gh api "repos/$Repo/environments/release/deployment-branch-policies" --jq ".branch_policies[].name" 2>$null)
    if ($LASTEXITCODE -ne 0 -or (($places | Sort-Object) -join " ") -ne "main v*") { "it is not limited to main and the tags v*" }
}
