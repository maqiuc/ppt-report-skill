param(
  [Parameter(Mandatory=$true)][string]$Src,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [int]$Width = 1920,
  [int]$Height = 1080
)
# Export every slide of $Src to $OutDir\sNN.png via PowerPoint COM.
$ErrorActionPreference = "Stop"
$had = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = $null
$pres = $null
try {
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Open($Src, $true, $false, $false)
  New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
  $n = $pres.Slides.Count
  for ($i = 1; $i -le $n; $i++) {
    $p = Join-Path $OutDir ("s{0:D2}.png" -f $i)
    $pres.Slides.Item($i).Export($p, "PNG", $Width, $Height)
  }
  $pres.Close()
  $pres = $null
  Write-Output $n
} catch {
  Write-Error $_.Exception.Message
  exit 1
} finally {
  try { if ($pres -ne $null) { $pres.Close() } } catch {}
  try { if (($app -ne $null) -and (-not $had)) { $app.Quit() } } catch {}
}
