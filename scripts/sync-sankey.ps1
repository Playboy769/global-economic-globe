# sync-sankey.ps1
#
# Sankey 流向圖的唯一來源是 chart-tools/sankey-diagram.html（chart-tools 是巢狀獨立 repo）。
# globe-invest 的 /sankey 是部署鏡像：app/sankey/index.html ＋ app/sankey/_shared.js。
#
# 為什麼不能直接 copy：
#   - chart-tools 版用本地 vendor/（d3、d3-sankey、mermaid），globe-invest 沒有那些檔，
#     而且 server.js 對 /sankey 以外的路徑一律 path.join(APP_DIR, url)，相對路徑 vendor/x
#     會變成 /vendor/x 而 404 —— 所以改回 jsdelivr CDN。
#   - _shared.js 用絕對路徑 /sankey/_shared.js，跟著一起複製進 app/sankey/。
#   - 「← chart-tools」返回連結與「加入收集籃」按鈕只在本機工作台有意義，部署版拿掉。
#
# 用法（在 repo 根目錄）：
#   powershell -File scripts/sync-sankey.ps1            # 顯示差異並寫入
#   powershell -File scripts/sync-sankey.ps1 -DryRun    # 只顯示會不會變
# 寫入後要自己到 globe-invest/ commit + push（預設分支 master）。

param([switch]$DryRun)
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$src  = Join-Path $root 'chart-tools\sankey-diagram.html'
$srcShared = Join-Path $root 'chart-tools\_shared.js'
$dstDir = Join-Path $root 'globe-invest\app\sankey'
$dst  = Join-Path $dstDir 'index.html'
$dstShared = Join-Path $dstDir '_shared.js'

foreach ($p in @($src, $srcShared, $dstDir)) {
  if (-not (Test-Path $p)) { throw "找不到 $p" }
}

$utf8 = New-Object System.Text.UTF8Encoding($false)
$html = [IO.File]::ReadAllText($src, $utf8)

$rules = @(
  @{ From = '<script src="vendor/d3.min.js"></script>';        To = '<script src="https://cdn.jsdelivr.net/npm/d3@7/dist/d3.min.js"></script>' },
  @{ From = '<script src="vendor/d3-sankey.min.js"></script>'; To = '<script src="https://cdn.jsdelivr.net/npm/d3-sankey@0.12.3/dist/d3-sankey.min.js"></script>' },
  @{ From = '<script src="vendor/mermaid.min.js"></script>';   To = '<script src="https://cdn.jsdelivr.net/npm/mermaid@11.17.2/dist/mermaid.min.js"></script>' },
  @{ From = '<script src="_shared.js"></script>';              To = '<script src="/sankey/_shared.js"></script>' }
)
foreach ($r in $rules) {
  if (-not $html.Contains($r.From)) { throw "來源檔找不到預期字串：$($r.From)（chart-tools 版的 <head> 改過了？請更新本腳本）" }
  $html = $html.Replace($r.From, $r.To)
}
# 只在本機工作台有意義的兩個元素
$html = [regex]::Replace($html, '(?m)^[ \t]*<a class="back-link"[^\r\n]*\r?\n', '')
$html = [regex]::Replace($html, '(?m)^[ \t]*<button id="btnBasket">[^\r\n]*\r?\n', '')
$html = $html.Replace('<title>Sankey 流向圖｜chart-tools</title>', '<title>Sankey 流向圖編輯器</title>')
if ($html -match 'src="vendor/') { throw '還有沒改寫的 vendor/ 路徑' }

$shared = [IO.File]::ReadAllText($srcShared, $utf8)

function Test-Same($path, $text) {
  if (-not (Test-Path $path)) { return $false }
  $old = [IO.File]::ReadAllText($path, $utf8)
  return (($old -replace "`r`n", "`n") -eq ($text -replace "`r`n", "`n"))
}

$changed = @()
if (-not (Test-Same $dst $html))         { $changed += 'app/sankey/index.html' }
if (-not (Test-Same $dstShared $shared)) { $changed += 'app/sankey/_shared.js' }

if (-not $changed) { Write-Host 'globe-invest/app/sankey 已是最新，不需要同步。'; exit 0 }
Write-Host ('會更新：' + ($changed -join ', '))
if ($DryRun) { Write-Host '（-DryRun：未寫入）'; exit 0 }

[IO.File]::WriteAllText($dst, $html, $utf8)
[IO.File]::WriteAllText($dstShared, $shared, $utf8)
Write-Host '已寫入。接著在 globe-invest/ 檢查 git diff app/sankey，commit 並 push（master）。'
