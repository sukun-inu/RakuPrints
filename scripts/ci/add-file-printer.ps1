# CI の runner に、紙の代わりにファイルへ書き出すプリンターを 1 台作る（e2e/ の印刷のテストが使う）。
#
# ドライバーは Windows の「Microsoft Print to PDF」。ふつうはファイル名を聞く窓が出て止まるが、出力先（ポート）に
# ファイルのパスそのものを使うと、聞かずにそのファイルへ書く。アプリから見れば本物のプリンターなので、Windows の
# 印刷の仕組み（GDI・スプーラー）を端から端まで通せる。
#
# **runner の使い捨ての Windows でだけ動かす。** 手元のパソコンにはプリンターを増やさない（CI の外では止まる）。

param(
    [Parameter(Mandatory)][string]$PrinterName,
    [Parameter(Mandatory)][string]$OutputFile
)

$ErrorActionPreference = "Stop"
if ($env:GITHUB_ACTIONS -ne "true") { throw "this script adds a printer to Windows; it only runs on a CI runner" }

$driver = "Microsoft Print To PDF"
Set-Service Spooler -StartupType Automatic
Start-Service Spooler
if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) {
    Write-Host "enabling the Windows feature that provides '$driver'"
    Enable-WindowsOptionalFeature -Online -FeatureName "Printing-PrintToPDFServices-Features" -All -NoRestart | Out-Null
}
if (-not (Get-PrinterDriver -Name $driver -ErrorAction SilentlyContinue)) { Add-PrinterDriver -Name $driver }
Add-PrinterPort -Name $OutputFile
Add-Printer -Name $PrinterName -DriverName $driver -PortName $OutputFile
Get-Printer -Name $PrinterName | Format-List Name, DriverName, PortName, PrinterStatus
"RAKUPRINT_E2E_PRINTER=$PrinterName", "RAKUPRINT_E2E_OUTPUT=$OutputFile" | Out-File $env:GITHUB_ENV -Append -Encoding utf8
