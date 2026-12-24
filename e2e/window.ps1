# 動いているアプリの画面を、読み上げソフトと同じ仕組み（UI Automation）で読む。ボタンも押せる。
#
#   powershell -File e2e\window.ps1 -ProcessId 1234                    # いま見えている文を、1 行ずつ
#   powershell -File e2e\window.ps1 -ProcessId 1234 -Press "今すぐ更新"  # 出てくるのを待って押す
#
# マウスもキーボードも動かさないので、手元で回しても、使っている人の邪魔をしない。
param(
    [Parameter(Mandatory)][int]$ProcessId,
    [string]$Press = "",
    [int]$Seconds = 60
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$ui = [System.Windows.Automation.AutomationElement]
$anywhere = [System.Windows.Automation.TreeScope]::Descendants

function Is($Property, $Value) { [System.Windows.Automation.PropertyCondition]::new($Property, $Value) }

function Get-Window {
    # 画面の途中の部品は、読んでいるあいだに消えることがある。そのときは、次の回に読み直す。
    try { @($ui::RootElement.FindAll([System.Windows.Automation.TreeScope]::Children, (Is $ui::ProcessIdProperty $ProcessId))) }
    catch { @() }
}

if (-not $Press) {
    foreach ($window in Get-Window) {
        $window.Current.Name
        foreach ($part in $window.FindAll($anywhere, [System.Windows.Automation.Condition]::TrueCondition)) {
            if ($part.Current.Name) { $part.Current.Name }
        }
    }
    return
}

$button = [System.Windows.Automation.AndCondition]::new(
    (Is $ui::ControlTypeProperty ([System.Windows.Automation.ControlType]::Button)),
    (Is $ui::NameProperty $Press),
    (Is $ui::IsEnabledProperty $true))
$deadline = (Get-Date).AddSeconds($Seconds)
while ((Get-Date) -lt $deadline) {
    foreach ($window in Get-Window) {
        $found = $window.FindFirst($anywhere, $button)
        if ($found) {
            $found.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
            return
        }
    }
    Start-Sleep -Milliseconds 200
}
throw "no button '$Press' within $Seconds seconds"
