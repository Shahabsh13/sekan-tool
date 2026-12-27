# Sekan auto-import of temp files (فاکتور فروش): for each file -> tick first row, «تایید و حذف», set تاریخ فاکتور from the file, «تایید F9».
# -Test : does ONE file and stops before F9 (you check and press F9 yourself).   -Max N : at most N files.
# -Kind prod : production (تولید تک محصولی, Alt+F9, form «ترکیب و مونتاژ»); date from the file name (e.g. 24آذر).
param([switch]$Test, [int]$Max = 200, [string]$Folder = 'C:\Sokan\TempFiles', [ValidateSet('sales','prod')][string]$Kind = 'sales', [switch]$NegStop, [switch]$SortOnly, [switch]$NoEndSort, [switch]$CloseForm)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$ErrorActionPreference = 'Stop'
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'
function Log($s) { $line = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $s   # never dies on a locked log file
  for ($i = 0; $i -lt 20; $i++) { try { [IO.File]::AppendAllText($Log, $line + "`r`n", (New-Object Text.UTF8Encoding($false))); break } catch { Start-Sleep -Milliseconds 100 } }; try { Write-Host $line } catch {} }
trap { Log ("ERROR: " + $_.Exception.Message + " (line " + $_.InvocationInfo.ScriptLineNumber + ")"); exit 1 }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
Add-Type 'using System; using System.Runtime.InteropServices; public class M { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y); [DllImport("user32.dll")] public static extern void mouse_event(int f,int x,int y,int d,int e); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow(); [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }'
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]; $True_ = [System.Windows.Automation.Condition]::TrueCondition
$TW = [System.Windows.Automation.TreeWalker]::ControlViewWalker
function All($e) { $o = New-Object System.Collections.Generic.List[object]; if (-not $e) { return $o }; $st = New-Object System.Collections.Stack; $st.Push($e)
  while ($st.Count -and $o.Count -lt 4000) { $x = $st.Pop(); $o.Add($x)
    if ($x.Current.ControlType.ProgrammaticName -match 'Table|DataGrid' -and $x -ne $e) { continue }
    try { $c = $TW.GetFirstChild($x); while ($c -ne $null) { $st.Push($c); $c = $TW.GetNextSibling($c) } } catch {} }
  return $o }
function Named($e, $n) { return (All $e | Where-Object { $_.Current.Name.Trim() -eq $n } | Select-Object -First 1) }
function Nm($e) { if (-not $e) { return '' }; try { $n = [string]$e.Current.Name } catch { return '' }; return (($n -replace '\s+', ' ').Trim()) }
function Rect($e) { return $e.Current.BoundingRectangle }
function Front { try { $h = [M]::GetForegroundWindow(); $q = [uint32]0; [void][M]::GetWindowThreadProcessId($h, [ref]$q)
    if ($q -ne [uint32]$p.Id) { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle); Start-Sleep -Milliseconds 300; Log 'note: Sekan was not in front - brought it back.' } } catch {} }
function Keys($k) { Front; [System.Windows.Forms.SendKeys]::SendWait($k) }
function WaitFor($sec, [scriptblock]$sb, $ms = 250) { $t = Get-Date; do { $r = $null; try { $r = & $sb } catch {}; if ($r) { return $r }; Start-Sleep -Milliseconds $ms } while (((Get-Date) - $t).TotalSeconds -lt $sec); return $null }
Add-Type 'using System; using System.Runtime.InteropServices; public class W32 { [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h); }' -ErrorAction SilentlyContinue
# a closed window can still answer UIA with empty values: trust the real window handle, else an empty rectangle means gone
function Alive($e) { if (-not $e) { return $false }; try { $h = [int64]$e.Current.NativeWindowHandle; if ($h -ne 0) { return [W32]::IsWindowVisible([IntPtr]$h) }
    $r = $e.Current.BoundingRectangle; if ($r.IsEmpty -or $r.Width -lt 1) { return $false }; return (-not $e.Current.IsOffscreen) } catch { return $false } }
$script:cache = @{}
function Cached($key, [scriptblock]$sb) { $e = $script:cache[$key]; if (Alive $e) { return $e }; $e = & $sb; $script:cache[$key] = $e; return $e }
function FileAmt($f) { try { $t = [IO.File]::ReadAllText($f); $s = [decimal]0
    foreach ($m in [regex]::Matches($t, '<Aghlam>[\s\S]*?</Aghlam>')) { $j = [regex]::Match($m.Value, '<jamT>([\d.]+)</jamT>'); $x = [regex]::Match($m.Value, '<JamMaliat>([\d.]+)</JamMaliat>')
      if ($j.Success) { $s += [decimal]::Parse($j.Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture) }; if ($x.Success) { $s += [decimal]::Parse($x.Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture) } }
    return [math]::Round($s) } catch { return 0 } }
$Run = Join-Path $Dir 'run.csv'
function RunRow($day, $kind, $file, $amt, $status) { Add-Content -Path $Run -Value ('{0},{1},{2},{3},"{4}"' -f $day, $kind, $status, $amt, ($file -replace '"', '')) -Encoding UTF8 }
function ClickAt($x, $y) { Front; [void][M]::SetCursorPos([int]$x, [int]$y); Start-Sleep -Milliseconds 150; [M]::mouse_event(2,0,0,0,0); [M]::mouse_event(4,0,0,0,0); Start-Sleep -Milliseconds 500 }
function Mouse($b) { try { if ($b.Current.IsOffscreen) { return }; $r = Rect $b } catch { return }
  if ($r.IsEmpty -or $r.Width -lt 5 -or $r.Height -lt 5) { return }
  $sw = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea; $cx = $r.X + $r.Width / 2; $cy = $r.Y + $r.Height / 2
  if ($cx -lt 0 -or $cy -lt 0 -or $cx -gt $sw.Right -or $cy -gt $sw.Bottom) { return }   # never click the taskbar / off screen
  try { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle) } catch {}; ClickAt $cx $cy }
function Press($b) { try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { Mouse $b } }
function Shot($tag) { try { $sb = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $bmp = New-Object Drawing.Bitmap $sb.Width, $sb.Height; $gr = [Drawing.Graphics]::FromImage($bmp)
    $gr.CopyFromScreen($sb.Location, [Drawing.Point]::Empty, $sb.Size); $fn = Join-Path $Dir ('shot_{0:yyyyMMdd_HHmmss}_{1}.png' -f (Get-Date), $tag); $bmp.Save($fn); $gr.Dispose(); $bmp.Dispose(); Log "Screenshot: $fn" } catch {} }
function WinClose($w) { try { $w.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close(); return } catch {}
  $c = All $w | Where-Object { (Nm $_) -eq 'Close' } | Select-Object -First 1; if ($c) { Press $c } }
function NumOf($t) { $x = (EnDig ([string]$t)) -replace '[,\s٬]', ''; $v = [decimal]0; if ([decimal]::TryParse($x, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $v }; return $null }
function NumNear($root, $label) { $lab = All $root | Where-Object { $_.Current.Name.Trim() -eq $label } | Select-Object -First 1; if (-not $lab) { return $null }
  $ly = (Rect $lab).Y + (Rect $lab).Height/2; $lx = (Rect $lab).X
  $e = All $root | Where-Object { $_.Current.ClassName -like '*EDIT*' -and [math]::Abs(((Rect $_).Y + (Rect $_).Height/2) - $ly) -lt 15 -and (Rect $_).X -lt $lx } | Sort-Object { $lx - (Rect $_).X } | Select-Object -First 1
  if (-not $e) { return $null }; return (NumOf $e.Current.Name) }
$DoneF = Join-Path $Dir 'done.txt'
function KeyOf($f) { try { $md5 = [Security.Cryptography.MD5]::Create(); $h = [BitConverter]::ToString($md5.ComputeHash([IO.File]::ReadAllBytes($f))) -replace '-', ''; return ((Split-Path $f -Leaf) + '|' + $h) } catch { return $null } }
function IsDone($k) { if (-not $k -or -not (Test-Path $DoneF)) { return $false }; return [bool](Select-String -Path $DoneF -SimpleMatch -Pattern $k -Quiet) }
$PC = New-Object System.Globalization.PersianCalendar
function Jal($d) { '{0:0000}/{1:00}/{2:00}' -f $PC.GetYear($d), $PC.GetMonth($d), $PC.GetDayOfMonth($d) }
function FileDate($f) { $t = [IO.File]::ReadAllText($f); $m = [regex]::Match($t, '<datefactor>(\d{4}-\d{2}-\d{2})'); if ($m.Success) { return Jal ([datetime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd', $null)) }; return $null }
$MN = @('فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند')
function EnDig($t) { $o = ''; foreach ($c in $t.ToCharArray()) { $i = [int]$c; if ($i -ge 0x6F0 -and $i -le 0x6F9) { $o += [char]($i - 0x6F0 + 48) } elseif ($i -ge 0x660 -and $i -le 0x669) { $o += [char]($i - 0x660 + 48) } else { $o += $c } }; return $o }
function NameDate($f) { $n = EnDig ([IO.Path]::GetFileNameWithoutExtension($f)); $m = [regex]::Match($n, '_(\d{1,2})(' + ($MN -join '|') + ')_'); if (-not $m.Success) { return $null }
  $d = [int]$m.Groups[1].Value; $mo = [array]::IndexOf($MN, $m.Groups[2].Value) + 1; $now = Get-Date; $y = $PC.GetYear($now)
  if ($mo -gt $PC.GetMonth($now) -or ($mo -eq $PC.GetMonth($now) -and $d -gt $PC.GetDayOfMonth($now))) { $y-- }
  return ('{0:0000}/{1:00}/{2:00}' -f $y, $mo, $d) }
function DocDate($f) { if ($Kind -eq 'prod') { return NameDate $f } else { return FileDate $f } }
function Dialogs($procId) { return @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $procId))) | Where-Object { $_.Current.ClassName -eq '#32770' }) }
function WinOf($e) { $x = $e; for ($k = 0; $k -lt 15 -and $x; $k++) { try { if ($x.Current.ControlType.ProgrammaticName -eq 'ControlType.Window') { return $x } } catch { return $null }; $x = $TW.GetParent($x) }; return $null }
function SameEl($a, $b) { if (-not $a -or -not $b) { return $false }; try { return [System.Windows.Automation.Automation]::Compare($a, $b) } catch { return $false } }
# popup windows only: native UIA search for Window elements (fast), never the main window or the open form (no slow full-tree walk, no grid)
function PopWins { $o = New-Object System.Collections.Generic.List[object]; $wc = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)
  $c = @(); try { $c += @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id)))) } catch {}
  try { $c += @($main.FindAll($TS::Descendants, $wc)) } catch {}
  foreach ($w in $c) { if ((SameEl $w $main) -or (SameEl $w $form)) { continue }; try { if ($w.Current.IsOffscreen) { continue } } catch { continue }; $o.Add($w) }; return $o }
function MsgText($d) { return ((All $d | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { $_.Current.Name }) -join ' ') }

$p = Get-Process sokan -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $p) { Log 'Sekan is not open.'; exit 2 }
$main = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))) | Where-Object { $_.Current.ClassName -ne '#32770' } | Sort-Object { (Rect $_).Width * (Rect $_).Height } -Descending | Select-Object -First 1
try { $wp = $main.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern); if ($wp.Current.WindowVisualState -eq 'Minimized') { $wp.SetWindowVisualState('Maximized'); Start-Sleep 2 } } catch {}
try { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle) } catch {}; Start-Sleep 1
Log ("Sekan: " + $main.Current.Name + "  [$Kind]" + $(if ($Test) { '  [TEST: one file]' } else { '' }))
$FormName = $(if ($Kind -eq 'prod') { 'ترکیب و مونتاژ' } else { 'فروش' })
$script:needSort = $false
function SortDocs { # کنترل اسناد → «مرتب کردن اسناد» (instant, green toast)
  $tab = All $main | Where-Object { (Nm $_) -eq 'کنترل اسناد' } | Select-Object -First 1
  if (-not $tab) { Log 'note: tab «کنترل اسناد» not found - sort skipped'; return }
  Press $tab; Start-Sleep 1
  $b = All $main | Where-Object { (Nm $_) -like '*مرتب کردن*اسناد*' } | Select-Object -First 1
  if (-not $b) { Log 'note: «مرتب کردن اسناد» not found - sort skipped'; return }
  Press $b; Start-Sleep 3; Log 'Sorted documents («مرتب کردن اسناد»).'
  foreach ($d in (Dialogs $p.Id)) { $t = MsgText $d; Log "Message: $t"; $bs = @(All $d | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' }); if ($bs.Count -eq 1) { Press $bs[0] } else { Log 'Stopped: question after sorting.'; exit 4 } }
  $script:needSort = $false; Remove-Item $SortFlag -ErrorAction SilentlyContinue }
$SortFlag = Join-Path $Dir 'needsort.flag'
if ($SortOnly) { SortDocs; Log 'Sorted at the end of the run.'; exit 0 }
function FindForm { return (All $main | Where-Object { $_.Current.Name -eq $FormName -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' } | Select-Object -First 1) }
$n = 0
while ($n -lt $Max) {
  if ($Kind -eq 'prod') { $script:cache = @{}; $form = FindForm } else { $form = Cached 'form' { FindForm } }   # prod form closes after each save
  if (-not $form -and $Kind -eq 'prod') { try { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle) } catch {}; Start-Sleep -Milliseconds 500
    Keys('%{F9}'); $form = WaitFor 8 { FindForm } 400; $script:cache['form'] = $form
    if ($form) { Log 'Opened «ترکیب و مونتاژ» (Alt+F9).' } }
  if (-not $form -and $Kind -eq 'sales') { try { [void][M]::SetForegroundWindow([IntPtr]$main.Current.NativeWindowHandle) } catch {}; Start-Sleep -Milliseconds 500
    Keys('{F6}'); $form = WaitFor 10 { FindForm } 400; $script:cache['form'] = $form
    if ($form) { Log 'Opened «فروش» (F6).'; Start-Sleep 1 } }
  if (-not $form) { if ($Kind -eq 'prod') { Log 'Stopped: «ترکیب و مونتاژ» did not open with Alt+F9.' } else { Log 'Stopped: «فروش» did not open with F6.' }; Shot 'noform'; exit 3 }
  $files = @{}; Get-ChildItem $Folder -Filter *.Foxml -ErrorAction SilentlyContinue | ForEach-Object { $files[$_.FullName] = $_ }
  $dlg = All $form | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1
  if (-not $dlg) { $rd = Cached 'read' { All $form | Where-Object { $x = Nm $_; $x -like '*خواندن*موقت*' } | Select-Object -First 1 }
    if (-not $rd) { Log 'Button «خواندن فایل موقت» not found. Named items on form:'; All $form | Where-Object { $_.Current.Name } | ForEach-Object { Log ('  - ' + (Nm $_) + '  [' + $_.Current.ControlType.ProgrammaticName + ']') }; exit 3 }
    Press $rd
    $dlg = WaitFor 6 { All $form | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1 } 300 }
  if (-not $dlg -and $n -gt 0) {   # a late popup may still be open: confirm it, find the buttons again, retry once
    for ($r = 0; $r -lt 3; $r++) { $pb = PopupBtn (PopWins); if (-not $pb) { break }; Log "Info (late): $($pb[1])  -> $(Nm $pb[0])"; Press $pb[0]
      if ($pb[2]) { [void](WaitFor 5 { -not (Alive $pb[2]) } 200) } else { Start-Sleep 1 } }
    $script:cache = @{}; $form = Cached 'form' { FindForm }
    if ($form) { $rd = Cached 'read' { All $form | Where-Object { $x = Nm $_; $x -like '*خواندن*موقت*' } | Select-Object -First 1 }
      if ($rd) { Log 'Retry «خواندن فایل موقت».'; Press $rd; $dlg = WaitFor 8 { All $form | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1 } 300 } } }
  if (-not $dlg) { Log 'Temp-file list did not open.'; exit 3 }
  # dates of all files before (the chosen one gets deleted)
  $dates = @{}; $amts = @{}; $keys = @{}; foreach ($k in $files.Keys) { try { $dates[$k] = DocDate $k } catch {}; $keys[$k] = KeyOf $k; if ($Kind -eq 'sales') { $amts[$k] = FileAmt $k } }
  Press (Named $dlg 'هیچ'); Start-Sleep -Milliseconds 300
  $list = Named $dlg 'لیست فایل های موقت'
  $grid = All $list | Where-Object { (Rect $_).Height -gt 200 -and (Rect $_).Width -gt 500 -and $_.Current.Name -eq '' } | Sort-Object { (Rect $_).Height } | Select-Object -First 1
  $g = Rect $grid
  ClickAt ($g.X + $g.Width - 89) ($g.Y + 63)          # tick of the first row (column «انتخاب»)
  Press (Named $dlg 'تایید و حذف')
  # confirm «نسبت به حذف فایل موقت ... اطمینان دارید؟» -> بله
  $yes = WaitFor 6 { $r = $null
    $wins = @($main) + @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))))
    foreach ($w in $wins) { $q = All $w | Where-Object { $_.Current.Name -like '*حذف فایل موقت*اطمینان*' } | Select-Object -First 1
      if ($q) { Log "Confirm: $($q.Current.Name)"; $r = All $w | Where-Object { $_.Current.Name.Trim() -eq 'بله' } | Select-Object -First 1; break } }
    $r } 300
  if ($yes) { Press $yes; [void](WaitFor 8 { @($files.Keys | Where-Object { -not (Test-Path $_) }).Count -gt 0 } 250); Start-Sleep -Milliseconds 800 } else { Log 'No delete-confirm question seen.' }
  foreach ($d in (Dialogs $p.Id)) { $t = MsgText $d; Log "Message: $t"; Log 'Stopped (unexpected message).'; Shot 'msg'; exit 4 }
  $gone = @($files.Keys | Where-Object { -not (Test-Path $_) })
  if ($gone.Count -eq 0) { Log 'No file was taken (list empty or tick missed) - done.'; break }
  if ($gone.Count -eq 1 -and (IsDone $keys[$gone[0]])) { Log "Stopped: $(Split-Path $gone[0] -Leaf) was registered before (تکراری) - not saved. Clear the form by hand."; RunRow $dates[$gone[0]] $Kind (Split-Path $gone[0] -Leaf) 0 'dup'; Shot 'dup'; exit 6 }
  if ($gone.Count -gt 1) { Log "Stopped: $($gone.Count) files disappeared at once."; exit 4 }
  $f = $gone[0]; $jd = $dates[$f]; Log "Loaded: $(Split-Path $f -Leaf)  date $jd"
  if (-not $jd) { Log 'Stopped: no date in the file - set it by hand.'; exit 4 }
  # date of the invoice = «تاریخ فروش» that Sekan loaded from the file (fallback: the file itself)
  function DateNear($root, $label) { $lab = All $root | Where-Object { $_.Current.Name.Trim() -eq $label } | Select-Object -First 1; if (-not $lab) { return $null }
    $ly = (Rect $lab).Y + (Rect $lab).Height/2; $lx = (Rect $lab).X
    return (All $root | Where-Object { $_.Current.ClassName -like '*EDIT*' -and [math]::Abs(((Rect $_).Y + (Rect $_).Height/2) - $ly) -lt 15 -and (Rect $_).X -lt $lx -and $_.Current.Name -match '^\d{4}/\d{2}/\d{2}$' } | Sort-Object { $lx - (Rect $_).X } | Select-Object -First 1) }
  $fs = $(if ($Kind -eq 'sales') { DateNear $form 'تاریخ فروش:' } else { $null })
  if ($fs -and $fs.Current.Name -ne $jd) { Log "note: file date $jd, «تاریخ فروش» shows $($fs.Current.Name) - using file date" }
  $inv = $(if ($Kind -eq 'sales') { DateNear $form 'تاریخ فاکتور' } else { DateNear $form 'تاریخ سند:' })
  if ($inv -and $inv.Current.Name -eq $jd) { Log "Date already $jd." } else {
    Press (Cached 'f1' { All $form | Where-Object { (Nm $_) -eq 'مشخصات سند F1' } | Select-Object -First 1 })
    $sd = WaitFor 6 { $x = All $main | Where-Object { $_.Current.Name -eq 'مشخصات سند' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' } | Select-Object -First 1
      if (-not $x) { $x = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))) | Where-Object { $_.Current.Name -eq 'مشخصات سند' } | Select-Object -First 1 }; $x } 300
    if (-not $sd) { Log 'Stopped: «مشخصات سند» did not open.'; exit 4 }
    $ed = DateNear $sd 'تاریخ سند:'
    if (-not $ed) { Log 'Stopped: «تاریخ سند» box not found.'; exit 4 }
    try { $ed.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($jd); Start-Sleep -Milliseconds 400 } catch {}
    if ($ed.Current.Name -ne $jd) { Mouse $ed; Keys('{HOME}+{END}'); Start-Sleep -Milliseconds 200; Keys($jd); Start-Sleep -Milliseconds 300; Keys('{TAB}'); Start-Sleep -Milliseconds 500 }
    Log "تاریخ سند now: $($ed.Current.Name)"
    if ($ed.Current.Name -ne $jd) { Log 'Stopped: date did not take - fix this invoice by hand.'; exit 4 }
    $dn = All $sd | Where-Object { $_.Current.ClassName -like '*EDIT*' -and (EnDig $_.Current.Name) -match '^\d+[.,٫/]\d+$' } | Select-Object -First 1
    if ($dn) { $dv = EnDig $dn.Current.Name; Log "شماره سند: $dv"; $fr = [regex]::Match($dv, '[.,٫/](\d+)$').Groups[1].Value; if ($fr) { $fv = [int]($fr.PadRight(2, '0').Substring(0, 2)); if ($fv -ge 80) { $script:needSort = $true } elseif ($fv -ge 5) { Set-Content -Path $SortFlag -Value 1 } } }
    $sr = Rect $sd
    # green ✓ = second button from the left on the bottom row (first is red ✗)
    $btns = @(All $sd | Where-Object { $_.Current.ClassName -like '*BUTTON*' -and (Rect $_).Y -gt ($sr.Y + $sr.Height - 100) -and (Rect $_).Width -gt 40 } | Sort-Object { (Rect $_).X })
    Log "✓ candidates: $($btns.Count)"
    if ($btns.Count -ge 2) { Mouse $btns[1] } else { ClickAt ($sr.X + $sr.Width * 0.37) ($sr.Y + $sr.Height - 32) }
    $closed = WaitFor 4 { -not (Alive $sd) } 250; Start-Sleep -Milliseconds 300
    $still = $(if ($closed) { $null } else { All $main | Where-Object { $_.Current.Name -eq 'مشخصات سند' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' } | Select-Object -First 1 })
    if ($still) { Log '✓ did not close «مشخصات سند», clicking by position'; $sr = Rect $still; ClickAt ($sr.X + $sr.Width * 0.37) ($sr.Y + $sr.Height - 32); Start-Sleep 2
      foreach ($d in (Dialogs $p.Id)) { Log "Message: $(MsgText $d)" } }
    if ($Kind -eq 'sales') { $inv = DateNear $form 'تاریخ فاکتور'
      Log "تاریخ فاکتور now: $(if ($inv) { $inv.Current.Name } else { '?' })"
      if (-not $inv -or $inv.Current.Name -ne $jd) { Log 'Stopped: invoice date did not change - check by hand.'; exit 4 } }
    else { $pd = DateNear $form 'تاریخ سند:'
      Log "تاریخ سند (form) now: $(if ($pd) { $pd.Current.Name } else { '?' })"
      if ($pd -and $pd.Current.Name -ne $jd) { Log 'Stopped: production date did not change - check by hand.'; exit 4 } } }
  if ($Kind -eq 'sales') { $fv = NumNear $form 'جمع فاکتور'; $fa = $amts[$f]   # amount check before F9 (warning only)
    if ($fv -ne $null -and $fa -and [math]::Abs($fv - $fa) -gt 1) { Log "AMOUNT: file $fa, form «جمع فاکتور» $fv"; RunRow $jd $Kind ("amount file $fa form $fv") 0 'amt' } elseif ($fv -ne $null) { Log "Amount OK: $fv" } }
  $f9 = Cached 'f9' { All $form | Where-Object { (Nm $_) -eq 'تایید F9' } | Sort-Object { (Rect $_).Y } -Descending | Select-Object -First 1 }
  $fr9 = Rect $f9; Press $f9; Start-Sleep 1
  # «کالای مصرفی منفی شده است. عملیات را ادامه می دهید؟» (custom window, بله/خیر)
  $negN = 0
  for ($i = 0; $i -lt 8; $i++) { $neg = $null
    $wins = PopWins
    foreach ($w in $wins) { $q = All $w | Where-Object { $_.Current.Name -like '*منفی شده*' } | Select-Object -First 1; if ($q) { $neg = $w; break } }
    if (-not $neg) { if ($i -ge 1) { break }; Start-Sleep -Milliseconds 400; continue }
    $txt = Nm $q; Log "NEGATIVE: $txt"; Add-Content -Path (Join-Path $Dir 'negative.log') -Value ("{0:yyyy-MM-dd HH:mm} {1}  [{2}]" -f (Get-Date), $txt, $jd) -Encoding UTF8; RunRow $jd $Kind ($txt -replace ',', ' ') 0 'neg'
    if ($NegStop) { Log 'Stopped: negative stock (answer the question by hand).'; exit 5 }
    $yes = All $neg | Where-Object { (Nm $_) -eq 'بله' } | Select-Object -First 1
    if (-not $yes) { Log 'Stopped: «بله» not found on negative-stock question.'; exit 4 }
    Press $yes; Start-Sleep 1; $i = 0; $negN++; if ($negN -gt 15) { break } }
  # info popups («توجه»: «اعلام ثبت سند …», «آخرین بهای خرید …») with one button «تایید F9». Saving can take 10-20 s,
  # so wait up to 25 s for the first one, then 3 s after each. Found by text, or by structure (a «تایید» button that is not the form's F9).
  function SmallWin($b) { $x = $b; for ($k = 0; $k -lt 8; $k++) { $x = $TW.GetParent($x); if (-not $x) { return $false }
      $r = Rect $x; if ($r.Width -gt 400 -and $r.Height -gt 150) { return ($r.Width -lt 1000) } }; return $false }
  function PopupBtn($wins) {
    foreach ($w in $wins) {
      $q = All $w | Where-Object { $n = [string]$_.Current.Name; $n.Length -lt 200 -and $n -notlike '*===*' -and $_.Current.ControlType.ProgrammaticName -notin @('ControlType.Edit','ControlType.Document') -and ($n -like '*اعلام ثبت سند*' -or $n -like '*آخرین بهای خرید*' -or $n -like '*تعیین نشده*') } | Select-Object -First 1
      if ($q) { $pw = WinOf $q; if (-not $pw -or (SameEl $pw $form) -or (SameEl $pw $main)) { continue }
        $b = All $pw | Where-Object { $nb = Nm $_; $nb.Length -lt 40 -and $nb -like '*تایید*' -and $nb -notlike '*اعلام*' -and $nb -notlike '*آخرین*' -and $nb -notlike '*حذف*' -and
          ([math]::Abs((Rect $_).X - $fr9.X) -gt 40 -or [math]::Abs((Rect $_).Y - $fr9.Y) -gt 40) } | Sort-Object { (Rect $_).Y } | Select-Object -First 1
        if ($b) { return @($b, (Nm $q), $pw) } } }
    if ($Kind -ne 'prod') { return $null }   # structure search only for production
    foreach ($w in $wins) {
      $b = All $w | Where-Object { (Nm $_) -like '*تایید*' -and (Nm $_) -notlike '*منتخب*' -and (Nm $_) -notlike '*حذف*' -and
        ([math]::Abs((Rect $_).X - $fr9.X) -gt 40 -or [math]::Abs((Rect $_).Y - $fr9.Y) -gt 40) -and (SmallWin $_) } | Select-Object -First 1
      if ($b) { return @($b, '(popup)', (WinOf $b)) } }
    return $null }
  $seen = 0; $t1 = Get-Date
  while ($seen -lt 6) { try {
    $limit = $(if ($seen -gt 0) { $(if ($Kind -eq 'prod') { 3 } else { 1.5 }) } elseif ($Kind -eq 'prod') { 25 } else { 3 })
    if (((Get-Date) - $t1).TotalSeconds -gt $limit) { if ($seen -eq 0 -and $Kind -eq 'prod') { Log 'note: no «اعلام ثبت سند» seen' }; break }
    $pb = PopupBtn (PopWins)
    if (-not $pb) { Start-Sleep -Milliseconds 300; continue }
    Log "Info: $($pb[1])  -> $(Nm $pb[0])"; Press $pb[0]; $seen++
    if ($pb[2] -and -not (WaitFor 5 { -not (Alive $pb[2]) } 200)) { Log 'Stopped: popup did not close after «تایید» - not pressing again.'; Shot 'popup'; exit 4 }
    $t1 = Get-Date
  } catch { Log ("note: " + $_.Exception.Message + " (line " + $_.InvocationInfo.ScriptLineNumber + ")"); Start-Sleep 1 } }
  $t0 = Get-Date
  while (((Get-Date) - $t0).TotalSeconds -lt 20) {
    $ds = Dialogs $p.Id; if (-not $ds) { break }
    foreach ($d in $ds) { $t = MsgText $d; Log "Message: $t"
      $btns = @(All $d | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' })
      if ($btns.Count -eq 1) { Press $btns[0] } else { Log 'Stopped: question after F9 - answer it by hand.'; Shot 'question'; exit 4 } }
    Start-Sleep -Milliseconds 500 }
  if ($Kind -eq 'prod') { [void](WaitFor 6 { -not (FindForm) } 400) }   # wait for «ترکیب و مونتاژ» to close; next loop opens it again (Alt+F9)
  if ($Kind -eq 'sales') { $cl = WaitFor 4 { $v = NumNear $form 'جمع فاکتور'; ($v -eq $null -or $v -eq 0 -or ($fv -ne $null -and $v -ne $fv)) } 300   # after save the form is empty again
    if (-not $cl) { Log 'WARN: «فروش» did not clear after F9 - check this invoice.'; Shot 'check'; RunRow $jd $Kind (Split-Path $f -Leaf) 0 'check' } }
  elseif (FindForm) { Log 'WARN: «ترکیب و مونتاژ» still open after F9 - check this document.'; Shot 'check'; RunRow $jd $Kind (Split-Path $f -Leaf) 0 'check' }
  if ($keys[$f]) { for ($i = 0; $i -lt 10; $i++) { try { [IO.File]::AppendAllText($DoneF, ("{0}`t{1}`t{2:yyyy-MM-dd HH:mm}`r`n" -f $keys[$f], $jd, (Get-Date)), (New-Object Text.UTF8Encoding($false))); break } catch { Start-Sleep -Milliseconds 100 } } }
  $n++; Log "Registered $n ($Kind)."; RunRow $jd $Kind (Split-Path $f -Leaf) $(if ($Kind -eq 'sales') { $amts[$f] } else { 0 }) 'ok'
  if ($script:needSort) { SortDocs }
  if ($Test) { if (-not $NoEndSort -and (Test-Path $SortFlag)) { SortDocs }; Log "TEST: one $Kind file registered - check it in Sekan."; exit 0 }
}
if ($CloseForm) { $script:cache = @{}; $fm = FindForm   # close the form so the next step starts clean
  if ($fm) { $d = All $fm | Where-Object { $_.Current.Name -eq 'فایل های موقت' } | Select-Object -First 1; if ($d) { WinClose $d; Start-Sleep -Milliseconds 700 }
    if (FindForm) { WinClose (FindForm); if (WaitFor 6 { -not (FindForm) } 400) { Log "Closed «$FormName»." } else { Log "Stopped: «$FormName» did not close - close it by hand."; Shot 'close'; exit 4 } }
    foreach ($dd in (Dialogs $p.Id)) { Log "Message: $(MsgText $dd)"; Log 'Stopped (question on close).'; Shot 'close'; exit 4 } } }
if (-not $NoEndSort -and (Test-Path $SortFlag)) { SortDocs }
Log "Done: $n $Kind file(s) registered."
