# Long-lived PowerPoint COM render worker.
# Protocol (stdin/stdout, UTF-8, tab separated):
#   EXPORT\t<src>\t<outDir>\t<which>     which = "*" or "1,3,5"
#   replies: OK\t<total slides>   /   ERR\t<message>
#   PING -> OK
#   QUIT -> exit
$ErrorActionPreference = "Stop"
try { [Console]::InputEncoding = [System.Text.Encoding]::UTF8 } catch {}
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$had = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = $null
[Console]::Out.WriteLine("READY")
[Console]::Out.Flush()
while ($true) {
  $line = [Console]::In.ReadLine()
  if ($line -eq $null -or $line -eq "QUIT") { break }
  if ($line -eq "PING") { [Console]::Out.WriteLine("OK"); [Console]::Out.Flush(); continue }
  if (-not $line.StartsWith("EXPORT")) { continue }
  $pres = $null
  try {
    $parts = $line.Split("`t")
    $src = $parts[1]
    $out = $parts[2]
    $which = $parts[3]
    if ($app -eq $null) { $app = New-Object -ComObject PowerPoint.Application }
    $pres = $app.Presentations.Open($src, $true, $false, $false)
    New-Item -ItemType Directory -Force -Path $out | Out-Null
    $n = $pres.Slides.Count
    if ($which -eq "*") { $idxs = 1..$n } else { $idxs = $which.Split(",") | ForEach-Object { [int]$_ } }
    foreach ($i in $idxs) {
      if ($i -ge 1 -and $i -le $n) {
        $p = Join-Path $out ("s{0:D2}.png" -f $i)
        $pres.Slides.Item($i).Export($p, "PNG", 1920, 1080)
      }
    }
    $pres.Close()
    $pres = $null
    [Console]::Out.WriteLine("OK`t" + $n)
  } catch {
    try { if ($pres -ne $null) { $pres.Close() } } catch {}
    $msg = ($_.Exception.Message -replace "`r|`n", " ")
    [Console]::Out.WriteLine("ERR`t" + $msg)
  }
  [Console]::Out.Flush()
}
try { if (($app -ne $null) -and (-not $had)) { $app.Quit() } } catch {}
