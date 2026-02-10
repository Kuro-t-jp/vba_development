param(
    [Parameter(Mandatory = $true)]
    [string]$VbaFilePath,
    [Parameter(Mandatory = $false)]
    [string]$ExcelFilePath,
    [Parameter(Mandatory = $false)]
    [string]$ModuleName = "InjectedModule",
    [Parameter(Mandatory = $false)]
    [switch]$Visible = $true,
    [Parameter(Mandatory = $false)]
    [switch]$AutoOpen = $false,
    [Parameter(Mandatory = $false)]
    [switch]$Live = $false
)

$ErrorActionPreference = "Stop"

# 絶対パスの確保
$VbaFilePath = Resolve-Path $VbaFilePath
if ($ExcelFilePath) {
    if (Test-Path $ExcelFilePath) {
        $ExcelFilePath = $ExecutionContext.Session.Path.GetUnresolvedProviderPathFromPSPath($ExcelFilePath)
    }
    else {
        # まだ存在しないターゲットパス、または相対パスの場合
        $ExcelFilePath = $ExecutionContext.Session.Path.GetUnresolvedProviderPathFromPSPath($ExcelFilePath)
    }
}

if (-not (Test-Path $VbaFilePath)) {
    Write-Error "VBAファイルが見つかりません: $VbaFilePath"
    exit 1
}

$excel = $null
$workbook = $null
$isNewInstance = $true

try {
    if ($Live) {
        Write-Host "Liveモード: 実行中のExcelを探しています..."
        try {
            $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
            $isNewInstance = $false
            Write-Host "実行中のExcelが見つかりました。"
        }
        catch {
            Write-Warning "実行中のExcelが見つかりませんでした。新しく起動します。(エラー: $_)"
        }
    }

    if ($null -eq $excel) {
        Write-Host "Excelを起動中..."
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $Visible
        $excel.DisplayAlerts = $false
    }

    # ワークブックの特定・開く
    if ($Live -and (-not $isNewInstance)) {
        # 既存のExcelを使う場合
        if ($ExcelFilePath) {
            # パス指定があるなら、そのブックが開いているか確認
            $workbook = $excel.Workbooks | Where-Object { $_.FullName -eq $ExcelFilePath } | Select-Object -First 1
            if ($null -eq $workbook) {
                Write-Host "指定されたブックが開いていません。開きます: $ExcelFilePath"
                $workbook = $excel.Workbooks.Open($ExcelFilePath)
            }
            else {
                Write-Host "開いているブックを対象にします: $($workbook.Name)"
            }
        }
        else {
            # パス指定がないならActiveWorkbook
            try {
                $workbook = $excel.ActiveWorkbook
            }
            catch { }

            if ($null -eq $workbook) {
                # 開いてるブックがないなら新規作成
                Write-Host "アクティブなブックがありません。新規作成します。"
                $workbook = $excel.Workbooks.Add()
            }
            else {
                Write-Host "アクティブなブックを対象にします: $($workbook.Name)"
            }
        }
    }
    else {
        # 通常モード（またはLive失敗後の新規起動）
        if ($ExcelFilePath -and (Test-Path $ExcelFilePath)) {
            Write-Host "既存のワークブックを開いています: $ExcelFilePath"
            $workbook = $excel.Workbooks.Open($ExcelFilePath)
        }
        else {
            Write-Host "新しいワークブックを作成しています"
            $workbook = $excel.Workbooks.Add()
        }
    }

    # VBProjectへのアクセスが可能かチェックするヘルパー
    $project = $null
    try {
        $project = $workbook.VBProject
    }
    catch {
        # 一般的なCOMエラーをキャッチ
    }

    if ($null -eq $project) {
        Write-Error "重大なエラー: VBProject にアクセスできません。"
        Write-Error "Excelで「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする必要があります。"
        Write-Error "自動的に修正するには '.\enable_vba_trust.ps1' を実行してください。"
        Write-Error "手動で行う場合: ファイル > オプション > トラストセンター > トラストセンターの設定 > マクロの設定 > 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」にチェックを入れてください。"
        exit 1
    }

    # モジュールの追加
    # vtExt_ct_StdModule = 1
    Write-Host "モジュールを準備中: $ModuleName"
    
    # 既存のモジュールがある場合は削除
    $vbComponents = $workbook.VBProject.VBComponents
    $existingComp = $null
    
    try {
        $existingComp = $vbComponents.Item($ModuleName)
    }
    catch { }

    if ($existingComp) {
        Write-Host "既存のモジュール '$ModuleName' を削除しています..."
        $vbComponents.Remove($existingComp)
    }

    Write-Host "新しい標準モジュールを追加しています..."
    $module = $workbook.VBProject.VBComponents.Add(1) # 1 = 標準モジュール
    
    if (-not $module) {
        throw "新しいモジュールオブジェクトの追加に失敗しました。"
    }

    Write-Host "モジュール名を '$ModuleName' に変更しています..."
    try {
        $module.Name = $ModuleName
    }
    catch {
        Write-Warning "モジュール名の変更に失敗しました。デフォルト名を維持します: $($module.Name). エラー: $_"
    }

    # VBAコードの読み込み
    Write-Host "ファイルからVBAコードを読み込んでいます..."
    $vbaCode = Get-Content $VbaFilePath -Raw -Encoding UTF8
    
    Write-Host "CodeModuleにコードを注入しています..."
    if (-not $module.CodeModule) {
        throw "モジュールの CodeModule が null です。"
    }
    $module.CodeModule.AddFromString($vbaCode)
    
    Write-Host "VBAコードの注入に成功しました。"

    # Liveモードならここで終了
    if ($Live) {
        # 上書き保存したいが、ロックされている場合がある
        try {
            if ($workbook.Path) {
                Write-Host "上書き保存しています..."
                $workbook.Save()
            }
            else {
                Write-Host "注意: 新規ブックのため自動保存していません。必要に応じて手動で保存してください。"
            }
        }
        catch {
            Write-Warning "保存中にエラーが発生しました: $_"
        }
        
        Write-Host "完了 (Liveモード: Excelは開いたままです)"
        return
    }

    # --- 以下、通常モード ---

    # 保存
    if (-not $ExcelFilePath) {
        $ExcelFilePath = Join-Path (Get-Location) "output.xlsm"
    }

    # ファイルパスが .xlsm または .xlsb で終わっていない場合、マクロ対応のために .xlsm を強制
    if ($ExcelFilePath -notmatch '\.xls[mb]$') {
        $ExcelFilePath = [System.IO.Path]::ChangeExtension($ExcelFilePath, ".xlsm")
    }

    Write-Host "保存先: $ExcelFilePath"
    
    if (Test-Path $ExcelFilePath) {
        Write-Host "既存のファイルを上書きしています..."
        Remove-Item $ExcelFilePath -Force
    }

    $workbook.SaveAs($ExcelFilePath, 52)
    
    if ($AutoOpen) {
        Write-Host "AutoOpenが指定されました。Excelを起動したままにします..."
        $excel.Visible = $true
    }

}
catch {
    Write-Error "スクリプトが失敗しました: $_"
    exit 1
}
finally {
    # クリーンアップ判定
    $shouldQuit = $true
    
    if ($Live) { $shouldQuit = $false }
    if ($AutoOpen) { $shouldQuit = $false }
    
    if ($shouldQuit) {
        Write-Host "クリーンアップ中..."
        if ($workbook) { 
            $workbook.Close($false) 
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
        }
        if ($excel) {
            $excel.Quit()
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    }
    else {
        if ($workbook) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null }
        if ($excel) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null }
    }
    
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
