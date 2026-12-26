<#
批量解压：只处理指定文件夹里的压缩包，其他文件一律不动。
分步执行：Scan -> Extract -> Verify -> Cleanup -> Consolidate（或 -Action All 一次跑完）。

示例：
  powershell extract_archives.ps1 -Root 'D:\Desktop\待解压缩文件' -Action Scan
  powershell extract_archives.ps1 -Root 'D:\Desktop\待解压缩文件' -Action All
  powershell extract_archives.ps1 -Root 'D:\Desktop\待解压缩文件' -Action Cleanup -PermanentDelete
#>

param(
    [Parameter(Mandatory = $true, Position = 0)][string]$Root,
    [ValidateSet('Scan', 'Extract', 'Verify', 'Cleanup', 'Consolidate', 'All')][string]$Action = 'Scan',
    [string]$OutputFolderName = '已解压文件',
    [switch]$Recurse,
    [switch]$Flat,
    [switch]$PermanentDelete,
    [string[]]$Extensions = @('.zip', '.rar', '.7z', '.tar', '.gz', '.tgz', '.bz2', '.xz', '.cab')
)

$ErrorActionPreference = 'Stop'
$sep = '=' * 60

function Write-Head($text) {
    Write-Output ''
    Write-Output $sep
    Write-Output "  $text"
    Write-Output $sep
}

function Get-ArchiveBaseName([string]$name) {
    $lower = $name.ToLower()
    foreach ($suf in @('.tar.gz', '.tar.bz2', '.tar.xz', '.tgz', '.tbz', '.txz', '.zip', '.rar', '.7z', '.tar', '.gz', '.bz2', '.xz', '.cab')) {
        if ($lower.EndsWith($suf)) { return $name.Substring(0, $name.Length - $suf.Length) }
    }
    return [IO.Path]::GetFileNameWithoutExtension($name)
}

function Test-ArchiveName([string]$name) {
    $lower = $name.ToLower()
    foreach ($ext in $Extensions) { if ($lower.EndsWith($ext.ToLower())) { return $true } }
    return $false
}

function Get-ScanItems([string]$root, [switch]$recurse) {
    $outDir = (Join-Path $root $OutputFolderName).TrimEnd('\', '/') + '\'
    $files = if ($recurse) { Get-ChildItem -LiteralPath $root -Recurse -File } else { Get-ChildItem -LiteralPath $root -File }
    $files | Where-Object {
        (Test-ArchiveName $_.Name) -and (-not $_.FullName.StartsWith($outDir, 'OrdinalIgnoreCase'))
    }
}

function Get-Tools {
    $t = @{}
    foreach ($p in @('C:\Program Files\7-Zip\7z.exe', 'C:\Program Files (x86)\7-Zip\7z.exe')) {
        if (Test-Path -LiteralPath $p) { $t.sevenZip = $p; break }
    }
    foreach ($p in @('C:\Program Files\WinRAR\UnRAR.exe', 'C:\Program Files (x86)\WinRAR\UnRAR.exe')) {
        if (Test-Path -LiteralPath $p) { $t.unrar = $p; break }
    }
    $w = Get-Command winget -ErrorAction SilentlyContinue
    if ($w) { $t.winget = $w.Source }
    $tar = Get-Command tar -ErrorAction SilentlyContinue
    if ($tar) { $t.tar = $tar.Source }
    return $t
}

function Get-EntryCount([string]$file, [hashtable]$tools) {
    # 优先用 tar 列表（zip/rar/7z/tar 均可读），失败则回退 7z
    if ($tools.tar) {
        $lines = @(& $tools.tar -tf $file 2>$null)
        if ($LASTEXITCODE -eq 0) {
            $n = ($lines | Where-Object { $_ -and -not $_.EndsWith('/') -and -not $_.EndsWith('\') }).Count
            if ($n -gt 0) { return $n }
        }
    }
    if ($tools.sevenZip) {
        $lines = @(& $tools.sevenZip l -ba $file 2>$null)
        if ($LASTEXITCODE -le 1) {
            $n = ($lines | Where-Object { $_ -match '^\d{4}-\d{2}-\d{2}' }).Count
            if ($n -gt 0) { return $n }
        }
    }
    return -1
}

function Invoke-Extract([string]$file, [string]$dir, [hashtable]$tools) {
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    if ($tools.sevenZip) { & $tools.sevenZip x -y "-o$dir" "--" $file 2>$null | Out-Null; return $LASTEXITCODE }
    if ($tools.unrar -and $file.ToLower().EndsWith('.rar')) { & $tools.unrar x -y -o+ $file "$dir\" 2>$null | Out-Null; return $LASTEXITCODE }
    if ($tools.tar) { & $tools.tar -xf $file -C $dir 2>$null; return $LASTEXITCODE }
    throw '没有可用的解压工具（7-Zip / UnRAR / tar 均未找到）'
}

function Get-ExtractedFiles([string]$dir) {
    if (-not (Test-Path -LiteralPath $dir)) { return @() }
    @(Get-ChildItem -LiteralPath $dir -Recurse -File -ErrorAction SilentlyContinue)
}

if (-not (Test-Path -LiteralPath $Root)) { throw "路径不存在: $Root" }
$Root = (Resolve-Path -LiteralPath $Root).Path
$tools = Get-Tools
$outDir = Join-Path $Root $OutputFolderName

$items = @(Get-ScanItems $Root -recurse:$Recurse)
$allFiles = @(if ($Recurse) { Get-ChildItem -LiteralPath $Root -Recurse -File } else { Get-ChildItem -LiteralPath $Root -File })
$skipCount = @($allFiles | Where-Object { -not (Test-ArchiveName $_.Name) }).Count

function Do-Scan {
    Write-Head '扫描结果'
    if ($items.Count -eq 0) { Write-Output '没有找到压缩包。'; return }
    $rows = foreach ($a in $items) {
        [pscustomobject]@{
            压缩包     = $a.Name
            大小MB     = [math]::Round($a.Length / 1MB, 2)
            解压目录   = (Join-Path $Root (Get-ArchiveBaseName $a.Name))
            已解压文件 = (Get-ExtractedFiles (Join-Path $Root (Get-ArchiveBaseName $a.Name))).Count
        }
    }
    $rows | Sort-Object 压缩包 | Format-Table -AutoSize | Out-String -Width 200 | Write-Output
    Write-Output "压缩包 $($items.Count) 个；非压缩包文件 $skipCount 个（不会处理）"
    Write-Output "解压工具：7-Zip=$(if ($tools.sevenZip) { '有' } else { '无' }) UnRAR=$(if ($tools.unrar) { '有' } else { '无' }) tar=$(if ($tools.tar) { '有' } else { '无' })"
}

function Do-Extract {
    Write-Head '开始解压'
    $ok = 0; $skip = 0; $fail = @()
    foreach ($a in $items) {
        $dir = Join-Path $Root (Get-ArchiveBaseName $a.Name)
        if ((Get-ExtractedFiles $dir).Count -gt 0) { Write-Output "[跳过] $($a.Name) 目标文件夹已有内容"; $skip++; continue }
        $code = Invoke-Extract $a.FullName $dir $tools
        $n = (Get-ExtractedFiles $dir).Count
        if ($code -le 1 -and $n -gt 0) { Write-Output "[成功] $($a.Name) -> $(Split-Path $dir -Leaf) ($n 个文件)"; $ok++ }
        else { Write-Output "[失败] $($a.Name) exit=$code 解出=$n"; $fail += $a.Name }
    }
    Write-Output ''
    Write-Output "成功 $ok / 跳过 $skip / 失败 $($fail.Count)"
    if ($fail.Count -gt 0) { Write-Output "失败清单：$($fail -join ', ')" }
}

function Do-Verify {
    Write-Head '逐包核对（包内条目数 vs 解出文件数）'
    $pass = @(); $keep = @(); $results = @()
    foreach ($a in $items) {
        $dir = Join-Path $Root (Get-ArchiveBaseName $a.Name)
        $n = (Get-ExtractedFiles $dir).Count
        $e = Get-EntryCount $a.FullName $tools
        $obj = [pscustomobject]@{ 压缩包 = $a.Name; 包内条目 = $e; 解出 = $n; 判定 = '' }
        if ($e -gt 0 -and $n -gt 0 -and $e -eq $n) { $obj.判定 = '一致→可删'; $pass += $a }
        else { $obj.判定 = '不一致/无法核验→保留'; $keep += $a }
        $results += $obj
    }
    $results | Sort-Object 压缩包 | Format-Table -AutoSize | Out-String -Width 200 | Write-Output
    Write-Output "可删 $($pass.Count) 个；保留 $($keep.Count) 个"
    if ($keep.Count -gt 0) { Write-Output "保留清单：$((($keep | ForEach-Object Name)) -join ', ')" }
}

function Do-Cleanup {
    Write-Head '删除已核验通过的压缩包'
    if (-not $PermanentDelete) {
        Add-Type -AssemblyName Microsoft.VisualBasic -ErrorAction SilentlyContinue
    }
    $deleted = 0; $kept = @()
    foreach ($a in $items) {
        $dir = Join-Path $Root (Get-ArchiveBaseName $a.Name)
        $n = (Get-ExtractedFiles $dir).Count
        $e = Get-EntryCount $a.FullName $tools
        if ($e -gt 0 -and $n -gt 0 -and $e -eq $n) {
            if ($PermanentDelete) {
                Remove-Item -LiteralPath $a.FullName -Force
            } else {
                [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($a.FullName, 'OnlyErrorDialogs', 'SendToRecycleBin')
            }
            Write-Output "[删除] $($a.Name)"
            $deleted++
        } else {
            Write-Output "[保留] $($a.Name) (包内=$e 解出=$n)"
            $kept += $a.Name
        }
    }
    Write-Output ''
    Write-Output "已删除 $deleted 个（$(if ($PermanentDelete) { '永久删除' } else { '送入回收站，可还原' })）；保留 $($kept.Count) 个"
    if ($kept.Count -gt 0) { Write-Output "保留清单：$($kept -join ', ')" }
}

function Do-Consolidate {
    Write-Head "归集到「$OutputFolderName」"
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    $dirs = @(foreach ($a in $items) { Join-Path $Root (Get-ArchiveBaseName $a.Name) })
    $dirs = @($dirs | Where-Object { Test-Path -LiteralPath $_ })
    if ($dirs.Count -eq 0) { Write-Output '没有可归集的解压目录。'; return }

    if ($Flat) {
        $all = @($dirs | ForEach-Object { Get-ChildItem -LiteralPath $_ -Recurse -File })
        $dup = @($all | Group-Object Name | Where-Object Count -gt 1)
        if ($dup.Count -gt 0) {
            Write-Output "拍平后有重名文件 $($dup.Count) 组，已中止。重名示例：$((($dup | Select-Object -First 5).Name) -join ', ')"
            Write-Output '去掉 -Flat 可保留各压缩包的独立子文件夹。'
            return
        }
        foreach ($f in $all) { Move-Item -LiteralPath $f.FullName -Destination (Join-Path $outDir $f.Name) }
        foreach ($d in $dirs) {
            if (-not (Get-ChildItem -LiteralPath $d -Recurse -File -ErrorAction SilentlyContinue)) {
                Remove-Item -LiteralPath $d -Recurse -Force
            } else {
                Write-Output "[提示] $(Split-Path $d -Leaf) 里还有未搬走的文件，保留该文件夹"
            }
        }
        Write-Output "已拍平：$($all.Count) 个文件移入 $(Split-Path $outDir -Leaf)"
    } else {
        $moved = 0
        foreach ($d in $dirs) {
            $dest = Join-Path $outDir (Split-Path $d -Leaf)
            if (Test-Path -LiteralPath $dest) { Write-Output "[跳过] 目标已存在: $(Split-Path $d -Leaf)"; continue }
            Move-Item -LiteralPath $d -Destination $dest
            $moved++
        }
        Write-Output "已归集 $moved 个解压文件夹（保留每个压缩包一个子文件夹）"
    }

    $files = @(Get-ChildItem -LiteralPath $outDir -Recurse -File -ErrorAction SilentlyContinue)
    Write-Output "核对：$(Split-Path $outDir -Leaf) 内 $($files.Count) 个文件"
    if (-not $Flat) {
        $generic = @($files | Where-Object { $_.BaseName -match '^(image|img|video|photo|pic|file|pic)?\s*[_-]?\d*$' })
        if ($generic.Count -gt 0) { Write-Output "提示：$($generic.Count) 个文件是 image_1.jpg / video_1.ts 这类通用名，拍平会丢失归属信息，建议保留子文件夹。" }
    }
}

switch ($Action) {
    'Scan' { Do-Scan }
    'Extract' { Do-Extract }
    'Verify' { Do-Verify }
    'Cleanup' { Do-Cleanup }
    'Consolidate' { Do-Consolidate }
    'All' { Do-Scan; Do-Extract; Do-Verify; Do-Cleanup; Do-Consolidate }
}
Write-Output ''
