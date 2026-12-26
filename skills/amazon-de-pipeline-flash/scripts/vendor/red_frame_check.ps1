param(
    [Parameter(Mandatory = $true)][string[]]$Path,
    [string]$Sheet = 'Vorlage',
    [int]$FirstRow = 7,
    [int[]]$Cols = @(),
    [string]$ColsFile = '',
    [switch]$Fast,
    [int]$ProgressEvery = 0,
    [int]$FromRow = 7,
    [int]$ToRow = 0,
    [string]$Shard = ''
)

# 上架模板「红框」检测：读 Excel 渲染后的真实颜色（含条件格式），而非单元格静态格式。
# 用法：
#   & scripts\red_frame_check.ps1 -Path 工作\_fill_out\*.xlsm
#   & scripts\red_frame_check.ps1 -Path a.xlsm -ColsFile 工作\red_cols.txt -Fast -ProgressEvery 100
# 提速三招（大表必用；1446 行 x 298 列实测 1.0 s/行 -> 0.54 s/行，全量 775 s）：
#   1) -ColsFile：只查「有红框规则的列」。先跑 scripts\red_cols.py 生成清单——
#      模板 298 列里通常只有 130 列挂了红框 dxf，其余 168 列不可能出红框，直接不查（2.3x）；
#   2) -Fast：红框 dxf 四边同色时只读 xlEdgeLeft 并跳过 Interior（每格 2 次 COM 调用而非 10 次）；
#   3) 关自动重算 / ScreenUpdating / EnableEvents：脚本内部已做，不用再传。
# 注意：Excel 的 Color 是 BGR 整数，红色取低字节 %256；用 /65536 取会恒为 0。
# 注意：大表别信「抽检就够了」。阳性对照必做：复制一份副本清空 2 个已知必填格（别清 A 列，脚本按 A 列非空判行），
#       期望恰好报出那两格；否则 REDCOUNT=0 可能只是检查器没生效（261215DE 实测：清空 A8 导致整行被跳过，误以为 0 红）。
# 注意：进程里看不到 EXCEL.EXE 不代表脚本卡死——Excel.Application 可能被 WPS 接管到 et.exe，看 et 的 CPU 时间判断在不在跑。
# 注意：红框 != 必填。父体骨架行可能本就不该有该值，别为消红框乱补（99022 案例）。

$ErrorActionPreference = 'Stop'
if (-not $Cols -or $Cols.Count -eq 0) {
    if ($ColsFile) {
        $raw = (Get-Content -LiteralPath $ColsFile -Raw) -replace "`r|`n", ''
        $Cols = @($raw -split ',' | Where-Object { $_ -match '^\s*\d+\s*$' } | ForEach-Object { [int]$_.Trim() })
    }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$xl.EnableEvents = $false

try {
    foreach ($p in (Get-Item -LiteralPath $Path)) {
        Write-Output ("=== {0}" -f $p.Name)
        $wb = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $wb = $xl.Workbooks.Open($p.FullName, 0, $true)
            try { $xl.Calculation = -4135 } catch { }
            $ws = $wb.Worksheets.Item($Sheet)
            $lastRow = $ws.Cells($ws.Rows.Count, 1).End(-4162).Row
            $lastCol = $ws.Cells(4, $ws.Columns.Count).End(-4159).Column
            $startRow = if ($FromRow -ge $FirstRow) { $FromRow } else { $FirstRow }
            $endRow = if ($ToRow -gt 0 -and $ToRow -lt $lastRow) { $ToRow } else { $lastRow }

            $hdr = @{}
            for ($c = 1; $c -le $lastCol; $c++) { $v = $ws.Cells(4, $c).Text; if ($v) { $hdr[$c] = $v } }
            if ($Cols -and $Cols.Count -gt 0) { $colList = @($Cols) } else { $colList = 1..$lastCol }
            Write-Output ("START rows={0}..{1} cols={2} checking={3} fast={4} shard={5}" -f $startRow, $endRow, $lastCol, $colList.Count, [bool]$Fast, $Shard)

            $hits = New-Object System.Collections.ArrayList
            $rowsChecked = 0
            for ($r = $startRow; $r -le $endRow; $r++) {
                if (-not $ws.Cells($r, 1).Text) { continue }
                $rowsChecked++
                foreach ($c in $colList) {
                    $df = $ws.Cells($r, $c).DisplayFormat
                    $isRed = $false

                    if ($Fast) {
                        $edges = 7
                    } else {
                        $edges = 7, 8, 9, 10
                    }
                    foreach ($edge in $edges) {
                        $bc = $df.Borders.Item($edge).Color
                        if ($bc -lt 0) { continue }
                        $br = $bc % 256
                        $bg = [math]::Floor($bc / 256) % 256
                        $bb = [math]::Floor($bc / 65536) % 256
                        if ($br -ge 150 -and $bg -le 100 -and $bb -le 100) { $isRed = $true }
                    }

                    if (-not $Fast) {
                        $f = $df.Interior.Color
                        $fr = $f % 256
                        $fg = [math]::Floor($f / 256) % 256
                        $fb = [math]::Floor($f / 65536) % 256
                        if ($fr -ge 180 -and $fg -le 160 -and $fb -le 160 -and $f -ne 16777215) { $isRed = $true }
                    }

                    if ($isRed) {
                        [void]$hits.Add([pscustomobject]@{
                            Row = $r; Col = $c; Label = $hdr[$c]
                            Text = $ws.Cells($r, $c).Text
                        })
                    }
                }
                if ($ProgressEvery -gt 0 -and ($rowsChecked % $ProgressEvery) -eq 0) {
                    Write-Output ("PROG row={0} checked={1} red={2} elapsed={3:n0}s" -f $r, $rowsChecked, $hits.Count, $sw.Elapsed.TotalSeconds)
                }
            }

            Write-Output ("CHECKED_ROWS={0} REDCOUNT={1} ELAPSED={2:n0}s" -f $rowsChecked, $hits.Count, $sw.Elapsed.TotalSeconds)
            $hits | Group-Object Label | ForEach-Object {
                Write-Output ("REDCOL|{0}|{1}" -f $_.Name, $_.Count)
            }
            $hits | Select-Object -First 60 | ForEach-Object {
                Write-Output ("CELL|R{0}C{1}|{2}|{3}" -f $_.Row, $_.Col, $_.Label, $_.Text)
            }
        }
        finally {
            if ($wb) { $wb.Close($false) }
        }
    }
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
