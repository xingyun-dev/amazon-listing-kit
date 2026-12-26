# 增量补充：把后放进根目录的新一批压缩包 / 商品表，接着补进已有的四层结构。
#
# 用法（PowerShell，先自己写好 spec.json 与 groups.json）:
#   & "<skill>\scripts\add_batch.ps1" -Root "D:\Desktop\待解压缩文件" `
#       -Spec "<工作目录>\spec.json" -Groups "<工作目录>\groups.json" [-Extract]
#
# 与全量流程的区别:
#   - 只处理根目录里的新文件；已归集的四个子文件夹原样保留，不会被重复处理。
#   - 台账 rename_log.csv 追加写入，历史记录不丢。
#   - 命中已有系列的：先把旧合并表移进「已合并文件\_历史版本\」再整组重合并
#     （不往末尾硬插，避免浮动图片锚点错位），合并顺序沿用「已合并文件\.系列索引.json」。
#   - 对照表在原表上重建，历史原名通过 --prev 从上一版对照表继承。
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [Parameter(Mandatory = $true)][string]$Spec,
    [Parameter(Mandatory = $true)][string]$Groups,
    [string]$Prev = '',
    [string]$Python = '',
    [switch]$Extract,
    [switch]$SkipVerify,
    [string]$MergedDir = '已合并文件',
    [string]$RenamedDir = '已改名文件',
    [string]$UnmergedDir = '未合并文件',
    [string]$IndexName = '.系列索引.json',
    [string]$BackupSub = '_历史版本',
    [string]$TableName = '文件名修改对照表.xlsx'
)

$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONWARNINGS = 'ignore'
$Root = (Resolve-Path -LiteralPath $Root).Path
$SkillDir = $PSScriptRoot

function Resolve-Python([string]$p) {
    $cands = New-Object System.Collections.Generic.List[string]
    if ($p) { $cands.Add($p) }
    $cmdPy = Get-Command python -ErrorAction SilentlyContinue
    if ($cmdPy -and $cmdPy.Source) { $cands.Add($cmdPy.Source) }
    $condaPy = Join-Path $env:USERPROFILE '.conda\envs\amazon-de-flash\python.exe'
    if (Test-Path -LiteralPath $condaPy) { $cands.Add($condaPy) }
    $bases = Join-Path $env:LOCALAPPDATA 'Doubao\User Data\sandbox_runtime\bases'
    if (Test-Path -LiteralPath $bases) {
        $hits = Get-ChildItem -LiteralPath $bases -Filter python.exe -Recurse -ErrorAction SilentlyContinue
        foreach ($h in $hits) { $cands.Add($h.FullName) }
    }
    $fallbackPy = $null
    $seen = @{}
    foreach ($c in $cands) {
        if (-not $c -or $seen.ContainsKey($c)) { continue }
        $seen[$c] = $true
        if ($c -match 'WindowsApps\\python') { continue }
        if (-not (Test-Path -LiteralPath $c)) { continue }
        if (-not $fallbackPy) { $fallbackPy = $c }
        & $c -c "import openpyxl" *> $null
        if ($LASTEXITCODE -eq 0) { return $c }
    }
    if ($fallbackPy) {
        throw "找到 python ($fallbackPy) 但缺少 openpyxl 依赖，请先运行: `"$fallbackPy`" -m pip install openpyxl"
    }
    throw '未找到可用的 python.exe，请用 -Python 指定解释器路径'
}
$py = Resolve-Python $Python

$mergedPath = Join-Path $Root $MergedDir
$renamedPath = Join-Path $Root $RenamedDir
$unmergedPath = Join-Path $Root $UnmergedDir
$backupPath = Join-Path $mergedPath $BackupSub
foreach ($d in @($mergedPath, $renamedPath, $unmergedPath, $backupPath)) {
    if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

# 解压（可选）
if ($Extract) {
    "============================================================"
    "  第 1 步 解压新增压缩包"
    "============================================================"
    & (Join-Path $SkillDir 'extract_archives.ps1') -Root $Root -Action All
    if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) { throw "解压步骤失败 (exit=$LASTEXITCODE)" }
}

# 第 2 步 改名（台账追加）
"============================================================"
"  第 2 步 改名（台账追加模式）"
"============================================================"
$logPath = Join-Path $renamedPath 'rename_log.csv'
$rootLog = Join-Path $Root 'rename_log.csv'
if (-not (Test-Path -LiteralPath $logPath) -and (Test-Path -LiteralPath $rootLog)) {
    Move-Item -LiteralPath $rootLog -Destination $logPath
}
& $py (Join-Path $SkillDir 'rename_products.py') --folder $Root --spec $Spec --apply --append --log $logPath
if ($LASTEXITCODE -ne 0) { throw "改名有失败项（多为文件被 Excel 占用），关闭后重跑即可" }

# 读 groups 与系列索引
$gRaw = Get-Content -LiteralPath $Groups -Raw -Encoding UTF8 | ConvertFrom-Json
$g = [ordered]@{}
foreach ($p in $gRaw.PSObject.Properties) {
    $g[$p.Name] = @($p.Value)
}
$indexPath = Join-Path $mergedPath $IndexName
$index = [ordered]@{}
if (Test-Path -LiteralPath $indexPath) {
    $raw = Get-Content -LiteralPath $indexPath -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($p in $raw.PSObject.Properties) {
        $index[$p.Name] = [ordered]@{ out = $p.Value.out; files = @($p.Value.files) }
    }
}

function Resolve-Table([string]$name) {
    foreach ($d in @($Root, $renamedPath, $unmergedPath)) {
        $p = Join-Path $d $name
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}

# 第 3 步 命中已有系列的重合并（旧表先备份）
"============================================================"
"  第 3 步 合并（已有系列整组重做，旧表备份）"
"============================================================"
$verifyJobs = @()
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
foreach ($series in @($g.Keys)) {
    $newFiles = @($g[$series])
    $oldFiles = @()
    if ($index.Contains($series)) { $oldFiles = @($index[$series].files) }
    elseif (Test-Path -LiteralPath (Join-Path $mergedPath "product_${series}_合并.xlsx")) {
        "  [注意] 系列「$series」已有合并表但索引缺失，按文件名顺序重排，底稿可能不是原来那张"
    }
    $all = @($oldFiles + $newFiles | Select-Object -Unique)
    if ($all.Count -lt 2) {
        "  [跳过] 系列「$series」只有 1 张表，不该进系列组"
        continue
    }
    $paths = @()
    foreach ($f in $all) {
        $p = Resolve-Table $f
        if ($p) { $paths += $p } else { "  [缺失] 系列「$series」里的 $f 不在磁盘上" }
    }
    if ($paths.Count -lt 2) { "  [跳过] 系列「$series」可用源表不足 2 张"; continue }

    $out = Join-Path $mergedPath "product_${series}_合并.xlsx"
    if (Test-Path -LiteralPath $out) {
        $bak = Join-Path $backupPath ("product_${series}_合并_${stamp}.xlsx")
        Move-Item -LiteralPath $out -Destination $bak
        "  [备份] 旧合并表 -> $BackupSub\$(Split-Path $bak -Leaf)"
    }
    $base = $paths[0]
    $sources = @($paths | Select-Object -Skip 1)
    "  [合并] $series ：底稿 $(Split-Path $base -Leaf)，追加 $($sources.Count) 张"
    & (Join-Path $SkillDir 'merge_sheets.ps1') -Base $base -Sources $sources -Out $out
    if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) { throw "合并系列「$series」失败 (exit=$LASTEXITCODE)" }
    $verifyJobs += [pscustomobject]@{ Series = $series; Out = $out; Sources = @($paths) }
    $index[$series] = @{ out = (Split-Path $out -Leaf); files = @($all) }
}

# 第 4 步 校验
if (-not $SkipVerify -and $verifyJobs.Count -gt 0) {
    "============================================================"
    "  第 4 步 校验"
    "============================================================"
    $bad = @()
    foreach ($job in $verifyJobs) {
        "--- $($job.Series) ---"
        & $py (Join-Path $SkillDir 'verify_merge.py') --out $job.Out --sources $job.Sources
        if ($LASTEXITCODE -ne 0) { $bad += $job.Series }
    }
    if ($bad.Count -gt 0) { throw "这些系列校验不通过，先别交付：$($bad -join '、')" }
}

# 第 5 步 归集新表
"============================================================"
"  第 5 步 归集新表"
"============================================================"
$seriesFiles = @{}
foreach ($series in $index.Keys) { foreach ($f in $index[$series].files) { $seriesFiles[$f] = $series } }
$movedIn = 0; $movedOut = 0
foreach ($f in @(Get-ChildItem -LiteralPath $Root -File -Filter 'product_*.xls*' -ErrorAction SilentlyContinue)) {
    if ($seriesFiles.ContainsKey($f.Name)) {
        Move-Item -LiteralPath $f.FullName -Destination $renamedPath; $movedIn++
    }
    else {
        Move-Item -LiteralPath $f.FullName -Destination $unmergedPath; $movedOut++
        "  [注意] $($f.Name) 没归入任何系列，已放进 $UnmergedDir"
    }
}
"  并入系列 $movedIn 张 -> $RenamedDir；未归系列 $movedOut 张 -> $UnmergedDir"

# 第 6 步 重建对照表（历史原名从上一版继承）
"============================================================"
"  第 6 步 重建文件名修改对照表"
"============================================================"
$tmpGroups = Join-Path $env:TEMP ("cum_groups_{0}.json" -f (Get-Date -Format 'yyyyMMddHHmmssfff'))
try {
    $cum = [ordered]@{}
    foreach ($series in $index.Keys) {
        if ($index[$series].files -and @($index[$series].files).Count -ge 2) {
            $cum[$series] = @($index[$series].files)
        }
    }
    $cum | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $tmpGroups -Encoding UTF8

    $prevTable = $Prev
    if (-not $prevTable) { $prevTable = Join-Path $Root $TableName }
    $tableArgs = @(
        (Join-Path $SkillDir 'make_rename_table.py'),
        '--root', $Root,
        '--locations', "$RenamedDir,$UnmergedDir",
        '--log', 'rename_log.csv',
        '--groups', $tmpGroups,
        '--out', (Join-Path $Root $TableName)
    )
    if (Test-Path -LiteralPath $prevTable) { $tableArgs += @('--prev', $prevTable) }
    & $py @tableArgs
    if ($LASTEXITCODE -ne 0) { throw '对照表生成失败，见上面的警告' }

    # 第 7 步 写回系列索引
    $index | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $indexPath -Encoding UTF8
}
finally {
    Remove-Item -LiteralPath $tmpGroups -Force -ErrorAction SilentlyContinue
}

$totalLog = 0
if (Test-Path -LiteralPath $logPath) {
    $totalLog = @(Import-Csv -LiteralPath $logPath -Encoding UTF8).Count
}
"============================================================"
"  完成：本次处理 $($g.Keys.Count) 个系列，台账共 $totalLog 条"
"============================================================"