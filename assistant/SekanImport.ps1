# Sekan auto-import of temp files (فاکتور فروش): for each file -> tick first row, «تایید و حذف», set تاریخ فاکتور from the file, «تایید F9».
# -Test : does ONE file and stops before F9 (you check and press F9 yourself).   -Max N : at most N files.
param([switch]$Test, [int]$Max = 200, [string]$Folder = 'C:\Sokan\TempFiles')
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$ErrorActionPreference = 'Stop'
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'
function Log($s) { $line = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $s; Add-Content -Path $Log -Value $line -Encoding UTF8; Write-Host $line }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms
Add-Type 'using System; using System.Runtime.InteropServices; public class M { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y); [DllImport("user32.dll")] public static extern void mouse_event(int f,int x,int y,int d,int e); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); }'
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]; $True_ = [System.Windows.Automation.Condition]::TrueCondition
$TW = [System.Windows.Automation.TreeWalker]::ControlViewWalker
function All($e) { $o = New-Object System.Collections.Generic.List[object]; $st = New-Object System.Collections.Stack; $st.Push($e)
  while ($st.Count -and $o.Count -lt 4000) { $x = $st.Pop(); $o.Add($x)
    if ($x.Current.ControlType.ProgrammaticName -match 'Table|DataGrid' -and $x -ne $e) { continue }
    $c = $TW.GetFirstChild($x); while ($c -ne $null) { $st.Push($c); $c = $TW.GetNextSibling($c) } }
  return $o }
function Named($e, $n) { return (All $e | Where-Object { $_.Current.Name.Trim() -eq $n } | Select-Object -First 1) }
function Rect($e) { return $e.Current.BoundingRectangle }
function ClickAt($x, $y) { [void][M]::SetCursorPos([int]$x, [int]$y); Start-Sleep -Milliseconds 150; [M]::mouse_event(2,0,0,0,0); [M]::mouse_event(4,0,0,0,0); Start-Sleep -Milliseconds 500 }
function Mouse($e) { $r = Rect $e; ClickAt ($r.X + $r.Width/2) ($r.Y + $r.Height/2) }
function Press($b) { try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { Mouse $b } }
$PC = New-Object System.Globalization.PersianCalendar
function Jal($d) { '{0:0000}/{1:00}/{2:00}' -f $PC.GetYear($d), $PC.GetMonth($d), $PC.GetDayOfMonth($d) }
function FileDate($f) { $t = [IO.File]::ReadAllText($f); $m = [regex]::Match($t, '<datefactor>(\d{4}-\d{2}-\d{2})'); if ($m.Success) { return Jal ([datetime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd', $null)) }; return $null }
function Dialogs($procId) { return @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $procId))) | Where-Object { $_.Current.ClassName -eq '#32770' }) }
function MsgText($d) { return ((All $d | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { $_.Current.Name }) -join ' ') }

$p = Get-Process sokan -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $p) { Log 'Sekan is not open.'; exit 2 }
$main = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))) | Where-Object { $_.Current.ClassName -ne '#32770' } | Sort-Object { (Rect $_).Width * (Rect $_).Height } -Descending | Select-Object -First 1
try { $wp = $main.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern); if ($wp.Current.WindowVisualState -eq 'Minimized') { $wp.SetWindowVisualState('Maximized'); Start-Sleep 2 } } catch {}
try { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle) } catch {}; Start-Sleep 1
Log ("Sekan: " + $main.Current.Name + $(if ($Test) { '  [TEST: one file, no F9]' } else { '' }))
$n = 0
while ($n -lt $Max) {
  $form = All $main | Where-Object { $_.Current.Name -eq 'فروش' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' } | Select-Object -First 1
  if (-not $form) { Log 'Open «فاکتور فروش» in Sekan first.'; exit 3 }
  $files = @{}; Get-ChildItem $Folder -Filter *.Foxml -ErrorAction SilentlyContinue | ForEach-Object { $files[$_.FullName] = $_ }
  $dlg = All $form | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1
  if (-not $dlg) { $rd = Named $form 'خواندن از فایل موقت'; if (-not $rd) { Log 'Button «خواندن از فایل موقت» not found.'; exit 3 }; Press $rd; Start-Sleep 2
    $dlg = All $form | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1 }
  if (-not $dlg) { Log 'Temp-file list did not open.'; exit 3 }
  # dates of all files before (the chosen one gets deleted)
  $dates = @{}; foreach ($k in $files.Keys) { try { $dates[$k] = FileDate $k } catch {} }
  Press (Named $dlg 'هیچ'); Start-Sleep -Milliseconds 500
  $list = Named $dlg 'لیست فایل های موقت'
  $grid = All $list | Where-Object { (Rect $_).Height -gt 200 -and (Rect $_).Width -gt 500 -and $_.Current.Name -eq '' } | Sort-Object { (Rect $_).Height } | Select-Object -First 1
  $g = Rect $grid
  ClickAt ($g.X + $g.Width - 89) ($g.Y + 63)          # tick of the first row (column «انتخاب»)
  Press (Named $dlg 'تایید و حذف'); Start-Sleep 2
  # confirm «نسبت به حذف فایل موقت ... اطمینان دارید؟» -> بله
  $yes = $null
  for ($i = 0; $i -lt 6 -and -not $yes; $i++) {
    $wins = @($main) + @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))))
    foreach ($w in $wins) { $q = All $w | Where-Object { $_.Current.Name -like '*حذف فایل موقت*اطمینان*' } | Select-Object -First 1
      if ($q) { Log "Confirm: $($q.Current.Name)"; $yes = All $w | Where-Object { $_.Current.Name.Trim() -eq 'بله' } | Select-Object -First 1; break } }
    if (-not $yes) { Start-Sleep 1 } }
  if ($yes) { Press $yes; Start-Sleep 3 } else { Log 'No delete-confirm question seen.' }
  foreach ($d in (Dialogs $p.Id)) { $t = MsgText $d; Log "Message: $t"; Log 'Stopped (unexpected message).'; exit 4 }
  $gone = @($files.Keys | Where-Object { -not (Test-Path $_) })
  if ($gone.Count -eq 0) { Log 'No file was taken (list empty or tick missed) - done.'; break }
  if ($gone.Count -gt 1) { Log "Stopped: $($gone.Count) files disappeared at once."; exit 4 }
  $f = $gone[0]; $jd = $dates[$f]; Log "Loaded: $(Split-Path $f -Leaf)  date $jd"
  if (-not $jd) { Log 'Stopped: no date in the file - set it by hand.'; exit 4 }
  # date of the invoice = «تاریخ فروش» that Sekan loaded from the file (fallback: the file itself)
  function DateNear($root, $label) { $lab = All $root | Where-Object { $_.Current.Name.Trim() -eq $label } | Select-Object -First 1; if (-not $lab) { return $null }
    $ly = (Rect $lab).Y + (Rect $lab).Height/2; $lx = (Rect $lab).X
    return (All $root | Where-Object { $_.Current.ClassName -like '*EDIT*' -and [math]::Abs(((Rect $_).Y + (Rect $_).Height/2) - $ly) -lt 15 -and (Rect $_).X -lt $lx -and $_.Current.Name -match '^\d{4}/\d{2}/\d{2}$' } | Sort-Object { $lx - (Rect $_).X } | Select-Object -First 1) }
  $fs = DateNear $form 'تاریخ فروش:'
  if ($fs -and $fs.Current.Name -ne $jd) { Log "note: file date $jd, «تاریخ فروش» shows $($fs.Current.Name) - using file date" }
  $inv = DateNear $form 'تاریخ فاکتور'
  if ($inv -and $inv.Current.Name -eq $jd) { Log "Date already $jd." } else {
    Press (All $form | Where-Object { $_.Current.Name.Trim() -eq 'مشخصات سند F1' } | Select-Object -First 1); Start-Sleep 2
    $sd = All $main | Where-Object { $_.Current.Name -eq 'مشخصات سند' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' } | Select-Object -First 1
    if (-not $sd) { $sd = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))) | Where-Object { $_.Current.Name -eq 'مشخصات سند' } | Select-Object -First 1 }
    if (-not $sd) { Log 'Stopped: «مشخصات سند» did not open.'; exit 4 }
    $ed = DateNear $sd 'تاریخ سند:'
    if (-not $ed) { Log 'Stopped: «تاریخ سند» box not found.'; exit 4 }
    try { $ed.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($jd); Start-Sleep -Milliseconds 400 } catch {}
    if ($ed.Current.Name -ne $jd) { Mouse $ed; [System.Windows.Forms.SendKeys]::SendWait('{HOME}+{END}'); Start-Sleep -Milliseconds 200; [System.Windows.Forms.SendKeys]::SendWait($jd); Start-Sleep -Milliseconds 300; [System.Windows.Forms.SendKeys]::SendWait('{TAB}'); Start-Sleep -Milliseconds 500 }
    Log "تاریخ سند now: $($ed.Current.Name)"
    if ($ed.Current.Name -ne $jd) { Log 'Stopped: date did not take - fix this invoice by hand.'; exit 4 }
    $sr = Rect $sd
    # green ✓ = second button from the left on the bottom row (first is red ✗)
    $btns = @(All $sd | Where-Object { $_.Current.ClassName -like '*BUTTON*' -and (Rect $_).Y -gt ($sr.Y + $sr.Height - 100) -and (Rect $_).Width -gt 40 } | Sort-Object { (Rect $_).X })
    if ($btns.Count -ge 2) { Mouse $btns[1] } else { ClickAt ($sr.X + $sr.Width * 0.37) ($sr.Y + $sr.Height - 32) }
    Start-Sleep 2
    $inv = DateNear $form 'تاریخ فاکتور'
    Log "تاریخ فاکتور now: $(if ($inv) { $inv.Current.Name } else { '?' })"
    if (-not $inv -or $inv.Current.Name -ne $jd) { Log 'Stopped: invoice date did not change - check by hand.'; exit 4 } }
  if ($Test) { Log 'TEST: invoice loaded and date set. Check it and press F9 yourself.'; exit 0 }
  $f9 = All $form | Where-Object { $_.Current.Name.Trim() -eq 'تایید F9' } | Sort-Object { (Rect $_).Y } -Descending | Select-Object -First 1
  Press $f9; Start-Sleep 3
  $t0 = Get-Date
  while (((Get-Date) - $t0).TotalSeconds -lt 20) {
    $ds = Dialogs $p.Id; if (-not $ds) { break }
    foreach ($d in $ds) { $t = MsgText $d; Log "Message: $t"
      $btns = @(All $d | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' })
      if ($btns.Count -eq 1) { Press $btns[0] } else { Log 'Stopped: question after F9 - answer it by hand.'; exit 4 } }
    Start-Sleep 1 }
  $n++; Log "Registered $n."
}
Log "Done: $n invoice(s) registered."
