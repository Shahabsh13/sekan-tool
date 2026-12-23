# Sekan assistant runner. -Mode sales | prod | salesprod (day by day: sales first (F6), then production (Alt+F9)).  -Test: one file, no F9.
param([ValidateSet('sales','prod','salesprod')][string]$Mode = 'sales', [switch]$Test, [switch]$NegStop, [string]$Folder = 'C:\Sokan\TempFiles')
$ErrorActionPreference = 'Stop'
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'
function Log($s) { $line = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $s
  for ($i = 0; $i -lt 20; $i++) { try { [IO.File]::AppendAllText($Log, $line + "`r`n", (New-Object Text.UTF8Encoding($false))); break } catch { Start-Sleep -Milliseconds 100 } }; try { Write-Host $line } catch {} }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
function Shot($tag) { try { $sb = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $bmp = New-Object Drawing.Bitmap $sb.Width, $sb.Height; $gr = [Drawing.Graphics]::FromImage($bmp)
    $gr.CopyFromScreen($sb.Location, [Drawing.Point]::Empty, $sb.Size); $fn = Join-Path $Dir ('shot_{0:yyyyMMdd_HHmmss}_{1}.png' -f (Get-Date), $tag); $bmp.Save($fn); $gr.Dispose(); $bmp.Dispose(); Log "Screenshot: $fn" } catch {} }
$Idle = 60   # watchdog: no new log line for this long = stuck
$Engine = Join-Path $PSScriptRoot 'SekanImport.ps1'
$Hold = Join-Path $Folder '_hold'
function Restore { if (Test-Path $Hold) { Get-ChildItem $Hold -Filter *.Foxml | ForEach-Object { Move-Item $_.FullName -Destination $Folder -Force } } }
function Step($kind) { $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $Engine + '"'), '-Kind', $kind, '-Folder', ('"' + $Folder + '"'), '-NoEndSort', '-CloseForm'); if ($Test) { $a += '-Test' }; if ($NegStop) { $a += '-NegStop' }
  $pr = Start-Process powershell.exe -ArgumentList $a -PassThru -WindowStyle Hidden; $null = $pr.Handle
  $lw = $(if (Test-Path $Log) { (Get-Item $Log).LastWriteTime } else { Get-Date }); $last = Get-Date
  while (-not $pr.WaitForExit(1000)) { $now = $(try { (Get-Item $Log).LastWriteTime } catch { $lw }); if ($now -ne $lw) { $lw = $now; $last = Get-Date }
    if (((Get-Date) - $last).TotalSeconds -gt $Idle) { Log "Stopped: no progress for $Idle s ($kind) - Sekan looks stuck."; Shot 'stuck'; & taskkill.exe /PID $pr.Id /T /F | Out-Null; return 7 } }
  $pr.WaitForExit(); $c = $pr.ExitCode; if ($c -ne 0) { Log "Step $kind ended with code $c." }; return $c }
function Left($kind) { return @(Get-ChildItem $Folder -Filter *.Foxml | Where-Object { $_.Name -notlike '*Kharid*' -and (($kind -eq 'prod') -eq ($_.Name -like '*MixBuildFrmBuild*')) }).Count }
$PC = New-Object System.Globalization.PersianCalendar
$MN = @('فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند')
function EnDig($t) { $o = ''; foreach ($c in $t.ToCharArray()) { $i = [int]$c; if ($i -ge 0x6F0 -and $i -le 0x6F9) { $o += [char]($i - 0x6F0 + 48) } elseif ($i -ge 0x660 -and $i -le 0x669) { $o += [char]($i - 0x660 + 48) } else { $o += $c } }; return $o }
function IsProd($f) { return ([IO.Path]::GetFileName($f) -like '*MixBuildFrmBuild*') }
function DayOf($f) {
  if (IsProd $f) { $n = EnDig ([IO.Path]::GetFileNameWithoutExtension($f)); $m = [regex]::Match($n, '_(\d{1,2})(' + ($MN -join '|') + ')_'); if (-not $m.Success) { return $null }
    $d = [int]$m.Groups[1].Value; $mo = [array]::IndexOf($MN, $m.Groups[2].Value) + 1; $now = Get-Date; $y = $PC.GetYear($now)
    if ($mo -gt $PC.GetMonth($now) -or ($mo -eq $PC.GetMonth($now) -and $d -gt $PC.GetDayOfMonth($now))) { $y-- }
    return ('{0:0000}/{1:00}/{2:00}' -f $y, $mo, $d) }
  $t = [IO.File]::ReadAllText($f); $m = [regex]::Match($t, '<datefactor>(\d{4}-\d{2}-\d{2})'); if (-not $m.Success) { return $null }
  $g = [datetime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd', $null); return ('{0:0000}/{1:00}/{2:00}' -f $PC.GetYear($g), $PC.GetMonth($g), $PC.GetDayOfMonth($g)) }
$Flag = Join-Path $Dir 'needsort.flag'
function Finish($code) { Restore; if (Test-Path $Flag) { Log 'Sorting documents once at the end…'; & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $Engine -SortOnly | Out-Null }; Log "=== End (code $code) ==="; exit $code }
Set-Content -Path (Join-Path $Dir 'run.csv') -Value 'day,kind,status,amount,file' -Encoding UTF8
Restore   # files left aside by a stopped run come back first
Log "=== Assistant: mode $Mode$(if ($Test) { ' [TEST]' }) ==="
if ($Mode -ne 'salesprod') { $c = Step $Mode; if ($c -eq 0 -and -not $Test) { $l = Left $Mode; if ($l -gt 0) { Log "Stopped: $l $Mode file(s) not registered."; Finish 8 } }; Finish $c }
New-Item -ItemType Directory -Force -Path $Hold | Out-Null
$all = @(Get-ChildItem $Folder -Filter *.Foxml | Where-Object { $_.Name -notlike '*Kharid*' })
$days = @{}; foreach ($f in $all) { $d = DayOf $f.FullName; if (-not $d) { Log "no date, skipped: $($f.Name)"; continue }; if (-not $days[$d]) { $days[$d] = @() }; $days[$d] += $f.Name }
$order = @($days.Keys | Sort-Object)
Log ("Days: " + ($order -join ', '))
try {
  foreach ($day in $order) {
    Log "--- Day $day ---"
    Get-ChildItem $Folder -Filter *.Foxml | Where-Object { $days[$day] -notcontains $_.Name } | ForEach-Object { Move-Item $_.FullName -Destination $Hold -Force }
    $hasProd = @($days[$day] | Where-Object { $_ -like '*MixBuildFrmBuild*' }).Count -gt 0
    $hasSale = @($days[$day] | Where-Object { $_ -notlike '*MixBuildFrmBuild*' }).Count -gt 0
    if ($hasSale) { Log "Day $day : sales"; $c = Step 'sales'; if ($c -ne 0) { Log "Stopped at day $day (sales), code $c."; Finish $c }; if ($Test) { Log 'TEST done (sales of first day).'; Finish 0 }
      $l = Left 'sales'; if ($l -gt 0) { Log "Stopped at day $day : $l sales file(s) not registered."; Finish 8 } }
    if ($hasProd) { Log "Day $day : production"; $c = Step 'prod'; if ($c -ne 0) { Log "Stopped at day $day (production), code $c."; Finish $c }; if ($Test) { Log 'TEST done (production of first day).'; Finish 0 }
      $l = Left 'prod'; if ($l -gt 0) { Log "Stopped at day $day : $l production file(s) not registered."; Finish 8 } }
    Log "Day $day done."
    Restore }
  Log '=== All days done ==='
} finally { Restore }
Finish 0
