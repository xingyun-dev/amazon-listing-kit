<#
  阶段 −0.5：建当日交付目录并归位
  桌面\<YYMM>DE上架产品\<YYMMDD>DE\{待上架,实拍图,上传模板文件}
  已合并文件\product_* 与 未合并文件\product_*  -> 待上架\
  已解压文件\<压缩包名>\                        -> 实拍图\
  台账(已改名文件\、.系列索引.json、_历史版本\、文件名修改对照表.xlsx)留在原根目录不动。

  用法：
    & $ps -Root 'D:\Desktop\待解压缩文件'                 # 只打印计划（默认）
    & $ps -Root 'D:\Desktop\待解压缩文件' -Apply           # 真执行
    & $ps -Root '...' -Date '2026-12-09' -Market DE -Apply
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Root,
  [datetime]$Date = (Get-Date),
  [string]$Market = 'DE',
  [string]$Desktop,
  [switch]$Apply
)

$ErrorActionPreference = 'Stop'

if (-not $Desktop) { $Desktop = [Environment]::GetFolderPath('Desktop') }
if (-not (Test-Path -LiteralPath $Root)) { throw "入料根目录不存在：$Root" }
$Root = (Resolve-Path -LiteralPath $Root).Path

$srcMerged   = Join-Path $Root '已合并文件'
$srcSingle   = Join-Path $Root '未合并文件'
$srcPhotos   = Join-Path $Root '已解压文件'

$monthName = '{0}{1}上架产品' -f $Date.ToString('yyMM'), $Market
$dayName   = '{0}{1}'        -f $Date.ToString('yyMMdd'), $Market
$monthDir  = Join-Path $Desktop $monthName
$dayDir    = Join-Path $monthDir $dayName
$subNames  = @('待上架', '实拍图', '上传模板文件')

function Ensure-Dir([string]$Path) {
  if (Test-Path -LiteralPath $Path) { return $false }
  if ($Apply) { New-Item -ItemType Directory -Path $Path -Force | Out-Null }
  return $true
}

Write-Host "== 阶段 -0.5 建目录并归位（$(if ($Apply) { '执行' } else { '预演，不改动' })）=="
Write-Host ("桌面：{0}" -f $Desktop)

$created = @()
if (Ensure-Dir $monthDir) { $created += $monthDir }
if (Ensure-Dir $dayDir)   { $created += $dayDir }
foreach ($s in $subNames) {
  $p = Join-Path $dayDir $s
  if (Ensure-Dir $p) { $created += $p }
}
if ($created.Count) {
  $created | ForEach-Object { Write-Host ("  新建 {0}" -f $_) }
} else {
  Write-Host "  目录已存在，无需新建"
}

# ---- 收集待移动项 ----
$moves = @()   # @{ From; To; Kind }

foreach ($src in @($srcMerged, $srcSingle)) {
  if (-not (Test-Path -LiteralPath $src)) { continue }
  Get-ChildItem -LiteralPath $src -File -Force |
    Where-Object { $_.Name -like 'product_*.xls*' -and $_.Name -notlike '~$*' } |
    ForEach-Object { $moves += [pscustomobject]@{ From = $_.FullName; Name = $_.Name; To = (Join-Path (Join-Path $dayDir '待上架') $_.Name); Kind = '产品表' } }
}

if (Test-Path -LiteralPath $srcPhotos) {
  Get-ChildItem -LiteralPath $srcPhotos -Directory -Force |
    ForEach-Object { $moves += [pscustomobject]@{ From = $_.FullName; Name = $_.Name; To = (Join-Path (Join-Path $dayDir '实拍图') $_.Name); Kind = '实拍图' } }
}

if (-not $moves.Count) {
  Write-Host "  没有可移动的项（三个来源目录为空或不存在）"
}

# ---- 执行 ----
$done = @(); $skip = @()
foreach ($m in $moves) {
  if (Test-Path -LiteralPath $m.To) { $skip += $m; continue }
  if ($Apply) {
    try {
      Move-Item -LiteralPath $m.From -Destination $m.To
    } catch {
      throw "移动失败（文件可能被 WPS/Excel 占用）：$($m.From) -> $($m.To)；详情：$($_.Exception.Message)"
    }
  }
  $done += $m
}

Write-Host ("  移动 {0} 项（产品表 {1} / 实拍图 {2}）" -f $done.Count,
  (@($done | Where-Object Kind -eq '产品表').Count), (@($done | Where-Object Kind -eq '实拍图').Count))
$done | Sort-Object Kind, Name | ForEach-Object { Write-Host ("    [{0}] {1}" -f $_.Kind, $_.Name) }
$xlsHint = @($done | Where-Object { $_.Kind -eq '产品表' -and $_.Name.ToLower().EndsWith('.xls') })
if ($xlsHint.Count) {
  Write-Host ("  [提示] 含 {0} 个 .xls 产品表（ERP 导出实多为 .xlsx，第 0-3 步建议用 run_stage1.py 自动按字节复制为 工作\_in\*.xlsx）" -f $xlsHint.Count)
}

if ($skip.Count) {
  Write-Host ("  ! 目标已存在，跳过 {0} 项（未覆盖）：" -f $skip.Count)
  $skip | ForEach-Object { Write-Host ("     {0}" -f $_.Name) }
}

# ---- 剩余检查 ----
$left = @()
foreach ($p in @($srcMerged, $srcSingle, $srcPhotos)) {
  if (-not (Test-Path -LiteralPath $p)) { continue }
  $items = @(Get-ChildItem -LiteralPath $p -Force | Where-Object { $_.Name -notin @('.系列索引.json', '_历史版本') })
  if ($items.Count) { $left += ("{0} 剩 {1} 项：{2}" -f (Split-Path $p -Leaf), $items.Count, (($items.Name) -join ', ')) }
}
if ($left.Count) {
  Write-Host "  留在入料目录（应只是台账/残留）："
  $left | ForEach-Object { Write-Host ("    {0}" -f $_) }
}

Write-Host ("  目标：{0}" -f $dayDir)
if (-not $Apply) { Write-Host "  （预演模式，未做任何改动；加 -Apply 执行）" }