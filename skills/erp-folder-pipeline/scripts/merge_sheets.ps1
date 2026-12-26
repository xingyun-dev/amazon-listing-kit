# 用 Excel 原生复制粘贴把多张 ERP 商品表合并成一张，保留原格式与浮动缩略图。
#
# 用法（PowerShell）:
#   & "<skill>\scripts\merge_sheets.ps1" -Base "<底稿.xls>" -Sources "<s1.xls>","<s2.xls>" -Out "<输出.xlsx>"
#
# 语义:
#   - 以 -Base 为底稿（保留其表头、列宽、单元格格式），只把各 -Sources 的第 2 行到最后一行
#     整段 copy/paste 到末尾，等同于在 Excel 里手动复制粘贴。
#   - 区域 Copy -> Worksheet.Paste 会自动把锚定在该区域的浮动图片一并带过来；
#     但行高不会带，脚本逐行把源表行高补回（ERP 表通常是 50）。
#   - 不要手动逐个 Shape.Copy/Paste，会与区域粘贴重复，图片翻倍。
#   - 表头行由 -HeaderRows 指定，默认 1，不复制源表表头（否则出现重复表头）。

param(
    [Parameter(Mandatory = $true)][string]$Base,
    [Parameter(Mandatory = $true)][string[]]$Sources,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$HeaderRows = 1
)

$ErrorActionPreference = 'Stop'

function Resolve-Full([string]$p) {
    return [System.IO.Path]::GetFullPath($p)
}

function Prepare-ReadableExcel([string]$path, [ref]$tempList) {
    $full = Resolve-Full $path
    if (-not (Test-Path -LiteralPath $full)) { throw "文件不存在: $full" }
    # ERP 导出的 .xls 实为 .xlsx (ZIP 魔数 PK\x03\x04)；复制为临时 .xlsx 避免 Excel/WPS 弹窗或格式拒开
    if ([System.IO.Path]::GetExtension($full).ToLower() -eq '.xls') {
        $fs = [System.IO.File]::OpenRead($full)
        try {
            $buf = New-Object byte[] 4
            $n = $fs.Read($buf, 0, 4)
        } finally {
            $fs.Close()
        }
        if ($n -ge 4 -and $buf[0] -eq 0x50 -and $buf[1] -eq 0x4B -and $buf[2] -eq 0x03 -and $buf[3] -eq 0x04) {
            $tmp = Join-Path $env:TEMP ("erp_merge_{0}_{1}.xlsx" -f [guid]::NewGuid().ToString('N').Substring(0, 8), [System.IO.Path]::GetFileNameWithoutExtension($full))
            Copy-Item -LiteralPath $full -Destination $tmp -Force
            $tempList.Value += $tmp
            return $tmp
        }
    }
    return $full
}

function Get-LastDataRow($ws) {
    try {
        # xlFormulas=-4123, xlByRows=1, xlPrevious=2
        $cell = $ws.Cells.Find('*', $ws.Cells.Item(1, 1), -4123, 2, 1, 2, $false)
        if ($cell) { return [int]$cell.Row }
    } catch {}
    return [int]$ws.Cells.SpecialCells(11).Row
}

$outFull = Resolve-Full $Out
$outDir = Split-Path -Parent $outFull
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$tempFiles = @()
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $baseOpen = Prepare-ReadableExcel $Base ([ref]$tempFiles)
    $wb = $xl.Workbooks.Open($baseOpen)
    $ws = $wb.Worksheets.Item(1)

    $last = Get-LastDataRow $ws
    $next = $last + 1
    $baseShapes = [int]$ws.Shapes.Count

    foreach ($src in $Sources) {
        $srcOpen = Prepare-ReadableExcel $src ([ref]$tempFiles)
        $swb = $xl.Workbooks.Open($srcOpen, 0, $true)
        try {
            $sws = $swb.Worksheets.Item(1)
            $u = $sws.UsedRange
            $firstData = $HeaderRows + 1
            $srcLast = Get-LastDataRow $sws
            $nCols = [int]($u.Column + $u.Columns.Count - 1)

            if ($srcLast -lt $firstData) {
                "跳过（无数据行）: $src"
                continue  # 注意: finally 仍会关闭工作簿
            }
            $srcRows = $srcLast - $firstData + 1
            $srcShapes = [int]$sws.Shapes.Count
            $srcRange = $sws.Range($sws.Cells.Item($firstData, 1), $sws.Cells.Item($srcLast, $nCols))
            $srcRange.Copy() | Out-Null
            $dest = $ws.Cells.Item($next, 1)
            $ws.Paste($dest) | Out-Null

            for ($k = 0; $k -lt $srcRows; $k++) {
                $ws.Rows.Item($next + $k).RowHeight = $sws.Rows.Item($firstData + $k).RowHeight
            }

            "$([System.IO.Path]::GetFileName($src)): $srcRows 行 (源图 $srcShapes) -> 目标第 $next 行起"
            $next += $srcRows
        }
        finally {
            $swb.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($swb)
        }
    }

    if (Test-Path -LiteralPath $outFull) { Remove-Item -LiteralPath $outFull -Force }
    $wb.SaveAs($outFull, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
    "已保存: $outFull"
    "总行数（含表头）: $(Get-LastDataRow $ws)  图片张数: $($ws.Shapes.Count)（底稿 $baseShapes）"
}
finally {
    if ($wb) {
        $wb.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    foreach ($tf in $tempFiles) {
        Remove-Item -LiteralPath $tf -Force -ErrorAction SilentlyContinue
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
