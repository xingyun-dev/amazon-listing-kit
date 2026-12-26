param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$RulesJson,
    [string]$Sheet = '',
    [int]$FromRow = 7,
    [int]$ToRow = 0,
    [int]$AuxCol = 400,
    [int]$NegSamplePerCol = 2,
    [string]$Shard = 'all',
    [switch]$Diag
)

# 红框批量求值模式：把每列的条件格式红框公式写到临时副本的辅助列一次性求值，
# 只对 TRUE 候选格（及少量 FALSE 阴性抽样格）调用 DisplayFormat 复核。
# COM 调用量从 O(行×列) 降到 O(列 + 候选格)，与逐格模式判定口径完全一致。
# 前提：公式全部为绝对列+相对行引用（red_frame_rules.py 已排除 unsafe_cols）。

$ErrorActionPreference = 'Stop'
$stage = 'init'
trap {
    Write-Output ("PS_ERROR line={0} stage={1} msg={2}" -f $_.InvocationInfo.ScriptLineNumber, $stage, $_.Exception.Message)
    break
}
$rules = (Get-Content -LiteralPath $RulesJson -Raw -Encoding UTF8 | ConvertFrom-Json)
$ruleMap = @{}
foreach ($prop in $rules.rules.PSObject.Properties) {
    $ruleMap[[int]$prop.Name] = @($prop.Value)
}
function Build-Expr($rs) {
    $inner = '0'
    for ($j = $rs.Count - 1; $j -ge 0; $j--) {
        $r = $rs[$j]
        $val = if ($r.red) { '1' } else { '0' }
        $inner = 'IF(' + $r.f + ',' + $val + ',' + $inner + ')'
    }
    return '=' + $inner
}
$unsafe = @{}
foreach ($c in $rules.unsafe_cols) { $unsafe[[int]$c] = $true }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$xl.EnableEvents = $false
$comCalls = 0
$verifyCalls = 0

try {
    $p = Get-Item -LiteralPath $Path
    Write-Output ("=== {0}" -f $p.Name)
    $wb = $null
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $wb = $xl.Workbooks.Open($p.FullName, 0, $false)
        try { $xl.Calculation = -4105 } catch { }
        $sheetName = $Sheet
        $sheetCands = @('Vorlage', 'Template', 'Modèle', 'Modele', 'Modello', 'Plantilla', 'テンプレート')
        $ws = $null
        if ($sheetName) {
            try { $ws = $wb.Worksheets.Item($sheetName) } catch { $ws = $null }
        }
        if (-not $ws) {
            foreach ($cand in $sheetCands) {
                try {
                    $ws = $wb.Worksheets.Item($cand)
                    if ($ws) { $sheetName = $ws.Name; break }
                } catch { }
            }
        }
        if (-not $ws) {
            foreach ($w in $wb.Worksheets) {
                $wn = [string]$w.Name
                $wl = $wn.Trim().ToLower()
                foreach ($cand in $sheetCands) {
                    if ($wl -eq $cand.ToLower() -or $wl.Contains($cand.ToLower())) {
                        $ws = $w
                        $sheetName = $wn
                        break
                    }
                }
                if ($ws) { break }
            }
        }
        if (-not $ws) { throw "Cannot find localized template sheet in $($p.Name)" }
        Write-Output ("SHEET={0}" -f $sheetName)
        $lastRow = $ws.Cells($ws.Rows.Count, 1).End(-4162).Row
        $lastCol = $ws.Cells(4, $ws.Columns.Count).End(-4159).Column
        $startRow = if ($FromRow -ge 7) { $FromRow } else { 7 }
        $endRow = if ($ToRow -gt 0 -and $ToRow -lt $lastRow) { $ToRow } else { $lastRow }
        $nRows = $endRow - $startRow + 1
        if ($nRows -le 0) { throw "no rows: $startRow..$endRow" }

        $hdr = @{}
        for ($c = 1; $c -le $lastCol; $c++) { $v = $ws.Cells(4, $c).Text; if ($v) { $hdr[$c] = $v } }
        Write-Output ("START rows={0}..{1} cols={2} checking={3} fast=True shard={4} batch=True" -f $startRow, $endRow, $lastCol, $ruleMap.Count, $Shard)

        $AuxCol = [Math]::Max($AuxCol, $lastCol + 10)
        $auxRange = $ws.Range($ws.Cells($startRow, $AuxCol), $ws.Cells($endRow, $AuxCol))
        $aRange = $ws.Range($ws.Cells($startRow, 1), $ws.Cells($endRow, 1))
        $aVals = $aRange.Value2
        $comCalls += 1
        $aDim = $aVals.Rank
        $aLb = $aVals.GetLowerBound(0)
        $aLb1 = if ($aDim -eq 2) { $aVals.GetLowerBound(1) } else { 0 }
        $checkedRows = 0
        for ($i = 1; $i -le $nRows; $i++) {
            $a0 = if ($aDim -eq 2) { $aVals.GetValue($aLb + $i - 1, $aLb1) } else { $aVals.GetValue($aLb + $i - 1) }
            if ($null -ne $a0 -and [string]$a0 -ne '') { $checkedRows++ }
        }
        $candidates = New-Object System.Collections.ArrayList
        $negSamples = New-Object System.Collections.ArrayList

        foreach ($col in ($ruleMap.Keys | Sort-Object { [int]$_ })) {
            if ($unsafe.ContainsKey($col)) { continue }
            $fs = @($ruleMap[$col])
            if ($fs.Count -eq 0) { continue }
            $stage = "col=$col formula"
            $expr = Build-Expr $fs
            $auxRange.Formula = $expr
            $comCalls += 2
            $stage = "col=$col value2"
            $vals = $auxRange.Value2
            if ($null -eq $vals) { continue }
            $dim = $vals.Rank
            $lb = $vals.GetLowerBound(0)
            for ($i = 1; $i -le $nRows; $i++) {
                $r = $startRow + $i - 1
                $a0 = if ($aDim -eq 2) { $aVals.GetValue($aLb + $i - 1, $aLb1) } else { $aVals.GetValue($aLb + $i - 1) }
                if ($null -eq $a0 -or [string]$a0 -eq '') { continue }
                $v = if ($dim -eq 2) { $vals.GetValue($lb + $i - 1, $vals.GetLowerBound(1)) } else { $vals.GetValue($lb + $i - 1) }
                $truthy = ($v -is [bool] -and $v) -or ($v -is [int] -and $v -ne 0) -or ($v -is [double] -and $v -ne 0)
                if ($truthy) {
                    [void]$candidates.Add([pscustomobject]@{ Row = $r; Col = $col })
                } elseif ($NegSamplePerCol -gt 0 -and (($i + $col) % [Math]::Max(1, [int]($nRows / $NegSamplePerCol))) -eq 0) {
                    [void]$negSamples.Add([pscustomobject]@{ Row = $r; Col = $col })
                }
            }
        }
        $stage = 'clear_aux'
        $auxRange.Clear() | Out-Null
        if ($Diag) {
            $dist = $candidates | Group-Object Col | Sort-Object {[int]$_.Name}
            foreach ($g in ($dist | Select-Object -First 25)) {
                Write-Output ("DIAG_COL col={0} true={1} rules={2}" -f $g.Name, $g.Count, @($ruleMap[[int]$g.Name]).Count)
            }
            Write-Output ("DIAG_TOTAL cols_with_true={0} cand={1}" -f $dist.Count, $candidates.Count)
            return
        }

        # 对候选格 + 阴性抽样格调用 DisplayFormat 复核（红边判据与原脚本一致）
        $stage = 'verify'
        $hits = New-Object System.Collections.ArrayList
        $allVerify = @()
        foreach ($c in $candidates) { $allVerify += $c }
        foreach ($c in $negSamples) { $allVerify += $c }
        $vi = 0
        foreach ($cell in $allVerify) {
            $vi++
            $stage = "verify[#$vi] r=$($cell.Row) c=$($cell.Col)"
            $df = $ws.Cells($cell.Row, $cell.Col).DisplayFormat
            $bc = $df.Borders.Item(7).Color
            $verifyCalls += 2
            $isRed = $false
            if ($bc -ge 0) {
                $br = $bc % 256
                $bg = [math]::Floor($bc / 256) % 256
                $bb = [math]::Floor($bc / 65536) % 256
                if ($br -ge 150 -and $bg -le 100 -and $bb -le 100) { $isRed = $true }
            }
            if ($isRed) {
                [void]$hits.Add([pscustomobject]@{
                    Row = $cell.Row; Col = $cell.Col; Label = $hdr[$cell.Col]
                    Text = $ws.Cells($cell.Row, $cell.Col).Text
                })
            }
        }

        Write-Output ("BATCH candidate={0} neg_sample={1} aux_calls={2} verify_calls={3}" -f $candidates.Count, $negSamples.Count, $comCalls, $verifyCalls)
        Write-Output ("CHECKED_ROWS={0} REDCOUNT={1} ELAPSED={2:n1}s" -f $checkedRows, $hits.Count, $sw.Elapsed.TotalSeconds)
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
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
