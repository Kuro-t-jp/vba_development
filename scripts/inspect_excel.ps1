$ErrorActionPreference = "Stop"

try {
    # 実行中のExcelを取得
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    $workbook = $excel.ActiveWorkbook

    if ($null -eq $workbook) {
        Write-Warning "Excelは起動していますが、ブックが開かれていません。"
        exit
    }

    Write-Host "=== Active Workbook Info ==="
    Write-Host "Name: $($workbook.Name)"
    Write-Host "Path: $($workbook.Path)"
    Write-Host "Sheets: $($workbook.Sheets.Count)"
    Write-Host ""

    # シート情報の取得
    foreach ($sheet in $workbook.Sheets) {
        Write-Host "--- Sheet: $($sheet.Name) ---"
        
        # UsedRangeの取得
        $usedRange = $sheet.UsedRange
        $rowCount = $usedRange.Rows.Count
        $colCount = $usedRange.Columns.Count

        Write-Host "Used Range: Rows=$rowCount, Cols=$colCount"
        
        # データが多すぎる場合は先頭のみ表示（例: 10x10）
        $maxRow = [Math]::Min($rowCount, 10)
        $maxCol = [Math]::Min($colCount, 10)

        if ($rowCount -gt 0 -and $colCount -gt 0) {
            # ヘッダーとして列番号を表示
            $header = "   | " + ((1..$maxCol) -join " | ")
            Write-Host $header
            Write-Host ("-" * $header.Length)

            for ($r = 1; $r -le $maxRow; $r++) {
                $rowValues = @()
                for ($c = 1; $c -le $maxCol; $c++) {
                    $val = $sheet.Cells.Item($r, $c).Value2
                    if ($null -eq $val) { $val = "" }
                    $rowValues += $val
                }
                Write-Host (" {0,2}| {1}" -f $r, ($rowValues -join " | "))
            }
            
            if ($rowCount -gt 10 -or $colCount -gt 10) {
                Write-Host "... (Output truncated for readability)"
            }
        }
        else {
            Write-Host "(Empty Sheet)"
        }
        Write-Host ""
    }

}
catch {
    Write-Error "Excelの情報を取得できませんでした。Excelが起動していないか、アクセスできません。"
    Write-Error $_
}
