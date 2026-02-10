<#
.SYNOPSIS
    レジストリを変更してExcelの「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にします。
.DESCRIPTION
    このスクリプトは、現在のユーザーのExcel設定で "AccessVBOM" レジストリキーを 1 に設定します。
    これは、プログラムでVBAコードを注入または変更するスクリプトに必要です。
#>

$ErrorActionPreference = "Stop"

try {
    Write-Host "Excelのバージョンを検出しています..."
    $excel = New-Object -ComObject Excel.Application
    $version = $excel.Version
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    Write-Host "Excel バージョン: $version"
}
catch {
    Write-Warning "バージョンを取得するためにExcel COMを開始できませんでした。バージョン 16.0 (Office 2016/2019/365) と仮定します。"
    $version = "16.0"
}

$majorVersion = $version.Split('.')[0]
$regPath = "HKCU:\Software\Microsoft\Office\$majorVersion.0\Excel\Security"

if (-not (Test-Path $regPath)) {
    Write-Host "レジストリパスを作成しています: $regPath"
    New-Item -Path $regPath -Force | Out-Null
}

Write-Host "$regPath の AccessVBOM を 1 に設定しています"
try {
    Set-ItemProperty -Path $regPath -Name "AccessVBOM" -Value 1 -Type DWord -Force
    Write-Host "成功: 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が有効になりました。"
}
catch {
    Write-Error "レジストリキーの設定に失敗しました: $_"
    Write-Error "このスクリプトを管理者として実行するか、Excelのトラストセンターで手動で設定を有効にしてください。"
}
