# Sekan Tax: convert Sekan invoices to صورتحساب, starting from the row YOU select in «لیست فاکتور های سکان», down to the end of the list.
# Per row: F9 -> «تبدیل فاکتور به صورتحساب» F9 -> «صورتحساب»: date rule (send date - 11 days), «نوع دوم» when buyer IDs are empty,
# «محاسبه مجدد مجموع ارزش ریالی و ارزی», «ذخیره اطلاعات F9» (never F8), «خیر» -> next row.
# Never presses «عدم نیاز به ارسال» and never sends to the system.
# -Test : first row only (saved), then stops so you can check it.
param([switch]$Test, [switch]$Scan, [int]$Max = 1000, [int]$Days = 11)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$ErrorActionPreference = 'Stop'
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'; $Run = Join-Path $Dir 'taxconvert.csv'
function Log($s) { $line = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $s
  for ($i = 0; $i -lt 20; $i++) { try { [IO.File]::AppendAllText($Log, $line + "`r`n", (New-Object Text.UTF8Encoding($false))); break } catch { Start-Sleep -Milliseconds 100 } }; try { Write-Host $line } catch {} }
function Row($mabna, $status, $note) { try { [IO.File]::AppendAllText($Run, ('{0:yyyy-MM-dd HH:mm},{1},{2},"{3}"' -f (Get-Date), $mabna, $status, ($note -replace '"', '')) + "`r`n", (New-Object Text.UTF8Encoding($false))) } catch {} }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
Add-Type 'using System; using System.Runtime.InteropServices; public class M { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y); [DllImport("user32.dll")] public static extern void mouse_event(int f,int x,int y,int d,int e); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); }'
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]
$TW = [System.Windows.Automation.TreeWalker]::ControlViewWalker
$PC = New-Object Globalization.PersianCalendar
# walk a window but never inside a grid (reading the big grid freezes Sekan Tax)
function All($e) { $o = New-Object System.Collections.Generic.List[object]; if (-not $e) { return $o }; $st = New-Object System.Collections.Stack; $st.Push($e)
  while ($st.Count -and $o.Count -lt 3000) { $x = $st.Pop(); $o.Add($x)
    try { if ($x.Current.ControlType.ProgrammaticName -match 'Table|DataGrid' -and $x -ne $e) { continue } } catch { continue }
    $c = $TW.GetFirstChild($x); while ($c -ne $null) { $st.Push($c); $c = $TW.GetNextSibling($c) } }
  return $o }
function Nm($e) { try { return (([string]$e.Current.Name) -replace [char]0x064A, [char]0x06CC -replace [char]0x0643, [char]0x06A9 -replace [char]0x200C, '' -replace '\s+', ' ').Trim() } catch { return '' } }
function Rect($e) { return $e.Current.BoundingRectangle }
function EnDig($t) { $o = ''; foreach ($c in ([string]$t).ToCharArray()) { $i = [int]$c; if ($i -ge 0x6F0 -and $i -le 0x6F9) { $o += [char]($i - 0x6F0 + 48) } elseif ($i -ge 0x660 -and $i -le 0x669) { $o += [char]($i - 0x660 + 48) } else { $o += $c } }; return $o }
function Val($e) { $v = ''; try { $sel = $e.GetCurrentPattern([System.Windows.Automation.SelectionPattern]::Pattern).Current.GetSelection(); if ($sel.Count) { $v = Nm $sel[0] } } catch {}; if (-not $v) { try { $v = $e.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value } catch {} }; if (-not $v) { $v = Nm $e }; return (EnDig $v).Trim() }
function ClickAt($x, $y) { [void][M]::SetCursorPos([int]$x, [int]$y); Start-Sleep -Milliseconds 150; [M]::mouse_event(2,0,0,0,0); [M]::mouse_event(4,0,0,0,0); Start-Sleep -Milliseconds 400 }
function Mouse($e) { try { $r = Rect $e; if ($r.IsEmpty -or $r.Width -lt 5) { return $false }; ClickAt ($r.X + $r.Width/2) ($r.Y + $r.Height/2); return $true } catch { return $false } }
function Press($b) { try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { [void](Mouse $b) } }
function Keys($k) { [System.Windows.Forms.SendKeys]::SendWait($k) }
function Front($w) { try { [void][M]::SetForegroundWindow([IntPtr]$w.Current.NativeWindowHandle) } catch {}; Start-Sleep -Milliseconds 200 }
function WaitFor($sec, [scriptblock]$sb, $ms = 300) { $t = Get-Date; do { $r = $null; try { $r = & $sb } catch {}; if ($r) { return $r }; Start-Sleep -Milliseconds $ms } while (((Get-Date) - $t).TotalSeconds -lt $sec); return $null }
function Shot($tag) { try { $sb = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $bmp = New-Object Drawing.Bitmap $sb.Width, $sb.Height; $gr = [Drawing.Graphics]::FromImage($bmp)
    $gr.CopyFromScreen($sb.Location, [Drawing.Point]::Empty, $sb.Size); $fn = Join-Path $Dir ('shot_{0:yyyyMMdd_HHmmss}_{1}.png' -f (Get-Date), $tag); $bmp.Save($fn); $gr.Dispose(); $bmp.Dispose(); Log "Screenshot: $fn" } catch {} }
function Wins { return @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id)))) }
function FindWin($name) { $w = Wins | Where-Object { (Nm $_) -eq $name } | Select-Object -First 1; if ($w) { return $w }
  $w = @($AE::RootElement.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) | Where-Object { (Nm $_) -eq $name } | Select-Object -First 1; if ($w) { return $w }
  try { return (All $main | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' -and (Nm $_) -eq $name } | Select-Object -First 1) } catch { return $null } }
function Wheel($n) { [void][M]::SetCursorPos(960, 600); for ($i = 0; $i -lt [math]::Abs($n); $i++) { [M]::mouse_event(0x0800, 0, 0, $(if ($n -lt 0) { -120 } else { 120 }), 0); Start-Sleep -Milliseconds 120 } }
# the «صورتحساب» form is big: list its elements ONCE per invoice and reuse the list (elements stay live, positions are read fresh)
function ElsOf($root) { if ($script:formEls -and $script:form -and ($root -eq $script:form)) { return $script:formEls }; return (All $root) }
function Btn($root, $like, $notLike = '#none#') { $c = @(ElsOf $root | Where-Object { (Nm $_) -like $like -and (Nm $_) -notlike $notLike -and $_.Current.ControlType.ProgrammaticName -ne 'ControlType.Text' })
  $b = $c | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' } | Select-Object -First 1; if ($b) { return $b }; return ($c | Select-Object -First 1) }
# press, then if the window is still there click it with the mouse, then try the key
function PressGone($b, $win, $key) { if ($b) { Press $b; if (WaitFor 3 { -not (Alive $win) } 300) { return $true }; [void](Mouse $b); if (WaitFor 3 { -not (Alive $win) } 300) { return $true } }
  try { $win.SetFocus() } catch {}; Keys($key); return [bool](WaitFor 3 { -not (Alive $win) } 300) }
Add-Type 'using System; using System.Runtime.InteropServices; public class W32 { [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h); }' -ErrorAction SilentlyContinue
# a closed window can still answer UIA with empty values: trust the real window handle, else an empty rectangle means gone
function Alive($e) { if (-not $e) { return $false }; try { $h = [int64]$e.Current.NativeWindowHandle; if ($h -ne 0) { return [W32]::IsWindowVisible([IntPtr]$h) }
    $r = $e.Current.BoundingRectangle; if ($r.IsEmpty -or $r.Width -lt 1) { return $false }; return (-not $e.Current.IsOffscreen) } catch { return $false } }
# the input box to the left of a label on the same line
function Near($root, $labelLike) { $els = ElsOf $root
  $lab = $els | Where-Object { (Nm $_) -like $labelLike -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | Select-Object -First 1
  if (-not $lab) { $lab = $els | Where-Object { (Nm $_) -like $labelLike } | Select-Object -First 1 }; if (-not $lab) { return $null }
  $lr = Rect $lab; $ly = $lr.Y + $lr.Height/2
  return ($els | Where-Object { $t = $_.Current.ControlType.ProgrammaticName; $t -match 'Edit|ComboBox|Spinner|Pane|Custom' -and $_ -ne $lab -and
      ($r = Rect $_) -and -not $r.IsEmpty -and $r.Width -gt 40 -and $r.Height -lt 60 -and [math]::Abs(($r.Y + $r.Height/2) - $ly) -lt 20 -and $r.Right -le $lr.X + 10 } |
    Sort-Object { $(if ($_.Current.ClassName -match 'EDIT|COMBOBOX') { 0 } else { 100000 }) + ($lr.X - (Rect $_).Right) } | Select-Object -First 1) }
function JDate($s) { $m = [regex]::Match((EnDig $s), '(\d{4})/(\d{1,2})/(\d{1,2})'); if (-not $m.Success) { return $null }
  try { return $PC.ToDateTime([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value, 0, 0, 0, 0) } catch { return $null } }
function Jal($d) { '{0:0000}/{1:00}/{2:00}' -f $PC.GetYear($d), $PC.GetMonth($d), $PC.GetDayOfMonth($d) }
function SetDate($ed, $jd) { try { $ed.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($jd); Start-Sleep -Milliseconds 400 } catch {}
  if ((Val $ed) -notlike "*$jd*") { $t = $ed; $ch = All $ed | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Edit' } | Select-Object -First 1; if ($ch) { $t = $ch }
    [void](Mouse $t); Keys('{HOME}+{END}'); Start-Sleep -Milliseconds 200; Keys($jd); Start-Sleep -Milliseconds 300; Keys('{TAB}'); Start-Sleep -Milliseconds 500 }
  if ((Val $ed) -notlike "*$jd*") { [void](Mouse $ed); Keys('{HOME}+{END}'); Start-Sleep -Milliseconds 200; Keys(($jd -replace '/', '')); Start-Sleep -Milliseconds 300; Keys('{TAB}'); Start-Sleep -Milliseconds 500 }
  return ((Val $ed) -like "*$jd*") }
function Dump($w) { if (-not $w) { return }; $i = 0; foreach ($e in (All $w)) { if ($i -ge 160) { break }; try { $r = Rect $e; $t = $e.Current.ControlType.ProgrammaticName -replace 'ControlType\.', ''; if ($t -eq 'Text' -and -not (Nm $e)) { continue }; Log ("  [{0}] '{1}' v='{2}' cls={3} @{4:0},{5:0} {6:0}x{7:0}" -f $t, (Nm $e), (Val $e), $e.Current.ClassName, $r.X, $r.Y, $r.Width, $r.Height); $i++ } catch {} } }
$WinCond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)
function SubWins { $o = @(); foreach ($w in (Wins)) { $o += $w; try { $o += @($w.FindAll($TS::Descendants, $WinCond)) } catch {} }; return $o }   # native search: fast, finds owned message boxes
function FindMsg { $m = SubWins | Where-Object { $_.Current.ClassName -eq '#32770' } | Select-Object -First 1; if ($m) { return $m }
  return (All $main | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' -and ($_.Current.ClassName -eq '#32770' -or (Nm $_) -eq 'توجه') } | Select-Object -First 1) }
function FindSaved { $c = @(SubWins)
  foreach ($w in $c) { $n = Nm $w; if ($n -eq 'صورتحساب' -or $n -like '*تبدیل فاکتور*' -or $n -like '*مودیان*') { continue }
    if (All $w | Where-Object { (Nm $_) -like '*ذخیره شد*' } | Select-Object -First 1) { return $w } }; return $null }
function Stop($code, $msg, $tag) { Log "Stopped: $msg"; if ($tag) { Shot $tag }; if ($tag -in @('date','type','recalc','noform') -and $script:form) { Log 'Form elements:'; Dump $script:form }; Log "=== End (code $code) ==="; exit $code }

if ($Scan) { $p = Get-Process SokanTax -ErrorAction SilentlyContinue | Select-Object -First 1; if (-not $p) { [Windows.Forms.MessageBox]::Show('سکان تکس باز نیست.'); exit 2 }
  $out = Join-Path $Dir ('taxscan_{0:HHmmss}.txt' -f (Get-Date)); $sb = New-Object Text.StringBuilder
  foreach ($w in (Wins)) { [void]$sb.AppendLine("##### WINDOW '" + (Nm $w) + "' " + $w.Current.ClassName)
    $q = @($w); try { $q += @($w.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Window' }) } catch {}
    foreach ($x in $q) { if ($x -ne $w) { [void]$sb.AppendLine("=== CHILD WINDOW '" + (Nm $x) + "'") }
      foreach ($e in (All $x)) { try { $r = Rect $e; $t = $e.Current.ControlType.ProgrammaticName -replace 'ControlType\.', ''
        $pats = ($e.GetSupportedPatterns() | ForEach-Object { $_.ProgrammaticName -replace 'PatternIdentifiers\.Pattern|Pattern', '' }) -join '/'
        [void]$sb.AppendLine(("[{0}] '{1}' v='{2}' cls={3} id={4} @{5:0},{6:0} {7:0}x{8:0} {9} {10}" -f $t, (Nm $e), (Val $e), $e.Current.ClassName, $e.Current.AutomationId, $r.X, $r.Y, $r.Width, $r.Height, $pats, $(if ($e.Current.IsOffscreen) { 'OFF' } else { '' }))) } catch {} } } }
  [IO.File]::WriteAllText($out, $sb.ToString(), (New-Object Text.UTF8Encoding($true))); Start-Process notepad.exe $out; exit 0 }
Log "=== Sekan Tax convert$(if ($Test) { ' [TEST]' }) ==="
$p = Get-Process SokanTax -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $p) { Stop 2 'Sekan Tax is not open.' $null }
$main = Wins | Where-Object { (Nm $_) -like '*مودیان*' } | Select-Object -First 1
if (-not $main) { $main = Wins | Sort-Object { (Rect $_).Width * (Rect $_).Height } -Descending | Select-Object -First 1 }
$book = All $main | Where-Object { (Nm $_) -like 'دفتر مالی منتخب*' } | Select-Object -First 1
Log ("Book: " + (Nm $book))
if (-not (All $main | Where-Object { (Nm $_) -eq 'لیست فاکتور های سکان' } | Select-Object -First 1)) { Stop 3 'open «لیست فاکتورهای سکان» and select the first row to convert.' $null }

$n = 0; $skip = 0; $sk2 = 0; $last = $null; $seen = @{}
for ($k = 0; $k -lt $Max; $k++) {
  $t0 = Get-Date; $cb = $null; $jd = $null; $note = ''; $script:formEls = $null; $script:form = $null
  if ($k -gt 0) { Front $main; Keys('{DOWN}'); Start-Sleep -Milliseconds 300 }
  if (FindWin 'صورتحساب') { Stop 4 'a «صورتحساب» form is still open - close it first.' 'open' }
  Front $main; Keys('{F9}')
  # 1) «تبدیل فاکتور به صورتحساب» (or a message for a row that cannot be converted)
  $dlg = WaitFor 10 { $d = FindWin 'تبدیل فاکتور به صورتحساب'; if ($d) { $d } else { Wins | Where-Object { $_.Current.ClassName -eq '#32770' } | Select-Object -First 1 } }
  if (-not $dlg) { Stop 4 'nothing opened after F9.' 'nof9' }
  if ($dlg.Current.ClassName -eq '#32770') { $txt = (All $dlg | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { Nm $_ }) -join ' '
    $bs = @(All $dlg | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' })
    Log "Message: $txt"; if ($bs.Count -ne 1) { Stop 4 'question on F9 - answer it by hand.' 'question' }
    Press $bs[0]; Start-Sleep -Milliseconds 500; $skip++; Row '' 'skip' $txt; $sk2++; if ($sk2 -ge 3) { Log 'End: 3 skips in a row.'; break }; continue }
  $mb = Near $dlg 'شماره مبنا*'; $mabna = $(if ($mb) { Val $mb } else { '' })
  $subj = (All $dlg | Where-Object { (Val $_) -like '*اصلاحی*' } | Select-Object -First 1)
  Log "Row: مبنا $mabna"
  if (-not $mabna) { Log 'Dialog elements:'; Dump $dlg }
  if ($mabna -and ($mabna -eq $last -or $seen[$mabna])) { Press (Btn $dlg '*انصراف*'); Log "End of list (مبنا $mabna again)."; break }
  $last = $mabna; $seen[$mabna] = 1
  if ($subj) { Press (Btn $dlg '*انصراف*'); Start-Sleep -Milliseconds 700; $skip++; Log "Skipped: «اصلاحی» (already converted?) - مبنا $mabna"; Row $mabna 'skip' 'اصلاحی'; $sk2++; if ($sk2 -ge 3) { Log 'End: 3 skips in a row.'; break }; continue }
  $b = Btn $dlg '*تبدیل به صورتحساب*'; Log "Convert button: $(if ($b) { (Nm $b) + ' [' + $b.Current.ControlType.ProgrammaticName + ']' } else { 'not found' })"
  $ok = $false; if ($b) { Press $b; $ok = [bool](WaitFor 8 { FindWin 'صورتحساب' } 400)
    if (-not $ok -and -not (FindWin 'صورتحساب')) { [void](Mouse $b); $ok = [bool](WaitFor 8 { FindWin 'صورتحساب' } 400) } }   # no F9 key here: on «صورتحساب» F9 means save
  if (-not $ok) { Log 'Dialog elements:'; Dump $dlg; Stop 4 "«تبدیل به صورتحساب F9» did not work (مبنا $mabna)." 'convert' }
  # 2) «صورتحساب»
  $form = WaitFor 25 { FindWin 'صورتحساب' } 400
  $script:form = $form
  if (-not $form) { Log ('Windows: ' + ((@($AE::RootElement.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) | ForEach-Object { "'" + (Nm $_) + "' pid=" + $_.Current.ProcessId + ' ' + $_.Current.ClassName }) -join ' ; ')); try { Log ('Main children: ' + (($main.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition) | ForEach-Object { "'" + (Nm $_) + "' " + ($_.Current.ControlType.ProgrammaticName -replace 'ControlType\.', '') }) -join ' ; ')) } catch {}; $script:form = $null; Stop 4 "«صورتحساب» did not open (مبنا $mabna)." 'noform' }
  Front $form; Start-Sleep -Milliseconds 400
  $script:formEls = All $form
  if (-not $mabna) { $fm = Near $form 'شماره مبنا*'; if ($fm) { $mabna = Val $fm; Log "مبنا (from form): $mabna"; if ($seen[$mabna] -and -not $Test) { Log "End of list (مبنا $mabna again) - closing the form without saving."; Press (Btn $form '*بازگشت*'); $q = WaitFor 3 { Wins | Where-Object { $_.Current.ClassName -eq '#32770' } | Select-Object -First 1 }; if ($q) { $nb = Btn $q 'خیر'; if ($nb) { Press $nb } }; break }; $last = $mabna; $seen[$mabna] = 1 } }
  # date rule
  $sendE = Near $form '*تاریخ ارسال به سامانه*'; $baseE = Near $form '*مبنای تاریخ*'
  $sd = $(if ($sendE) { JDate (Val $sendE) } else { $null }); $bd = $(if ($baseE) { JDate (Val $baseE) } else { $null })
  if (-not $sd -or -not $bd) { Stop 4 "date boxes not read (ارسال '$(if ($sendE) { Val $sendE })', مبنا '$(if ($baseE) { Val $baseE })')." 'date' }
  $cut = $sd.AddDays(-$Days); $note = ''
  if ($bd -lt $cut) { $jd = Jal $cut
    if (-not (SetDate $baseE $jd)) { Stop 4 "مبنای تاریخ did not take $jd (shows '$(Val $baseE)')." 'date' }
    $note = "date $(Jal $bd) -> $jd"; Log "مبنای تاریخ: $(Jal $bd) -> $jd" } else { Log "مبنای تاریخ $(Jal $bd) ok (send $(Jal $sd))." }
  # type: «نوع دوم» when buyer economic and national IDs are both empty
  $eco = Near $form '*شماره اقتصادی خریدار*'; $nat = Near $form '*شماره ملی خریدار*'
  if ($eco -and $nat -and -not (Val $eco) -and -not (Val $nat)) {
    $cb = Near $form 'نوع صورتحساب*'; if (-not $cb) { Stop 4 '«نوع صورتحساب» not found.' 'type' }
    if ((Val $cb) -notlike '*نوع دوم*') {
      try { $cb.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern).Expand(); Start-Sleep -Milliseconds 500
        $LiCond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::ListItem)
        $it = WaitFor 1.5 { @($cb.FindAll($TS::Descendants, $LiCond)) | Where-Object { (Nm $_) -like 'نوع دوم*' } | Select-Object -First 1 } 150
        if (-not $it) { $it = WaitFor 1 { foreach ($w in (Wins)) { $x = @($w.FindAll($TS::Descendants, $LiCond)) | Where-Object { (Nm $_) -like 'نوع دوم*' } | Select-Object -First 1; if ($x) { $x; break } } } 200 }
        if ($it) { $it.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select() }
        try { $cb.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern).Collapse() } catch {} } catch {}
      Start-Sleep -Milliseconds 250
      if ((Val $cb) -notlike '*نوع دوم*') { Front $form; [void](Mouse $cb); Start-Sleep -Milliseconds 300; Keys('{ESC}'); Keys('{HOME}{DOWN}{ENTER}'); Start-Sleep -Milliseconds 500 }
      if ((Val $cb) -notlike '*نوع دوم*') { Stop 4 "«نوع دوم» did not take (shows '$(Val $cb)')." 'type' }
      Log '«نوع دوم» set.'; $note += ' type2' } } else { Log 'Buyer has an ID - type left as is.' }
  # recalc, then save
  $rc = Btn $form '*محاسبه مجدد*'; if (-not $rc) { Stop 4 '«محاسبه مجدد» not found.' 'recalc' }
  if ((Rect $rc).Bottom -gt 930) { try { $rc.SetFocus() } catch {}; Start-Sleep -Milliseconds 600 }   # WinForms scrolls a focused control into view
  for ($i = 0; $i -lt 3 -and (Rect $rc).Bottom -gt 930; $i++) { ClickAt 10 860 }   # page down: scrollbar track above the arrow
  for ($i = 0; $i -lt 60 -and (Rect $rc).Bottom -gt 930; $i++) { ClickAt 10 928 }   # else: the form's scrollbar down-arrow (bottom left)
  if ((Rect $rc).Bottom -gt 930) { $vs = All $form | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.ScrollBar' } | Select-Object -First 1; if ($vs) { $vr = Rect $vs; for ($i = 0; $i -lt 60 -and (Rect $rc).Bottom -gt 930; $i++) { ClickAt ($vr.X + $vr.Width/2) ($vr.Bottom - 8) } } }
  Log ("Recalc button at y={0:0}" -f (Rect $rc).Y)
  if ((Rect $rc).Bottom -gt 930) { Stop 4 '«محاسبه مجدد» could not be scrolled into view.' 'recalc' }
  [void](Mouse $rc); Start-Sleep -Milliseconds 300
  $dm = WaitFor 0.9 { FindMsg } 150
  if ($dm) { $bs = @(All $dm | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' }); Log "Message after recalc: $((All $dm | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { Nm $_ }) -join ' ')"
    if ($bs.Count -eq 1) { Press $bs[0]; Start-Sleep -Milliseconds 500 } else { Stop 4 'question after recalc.' 'recalc' } }
  if ($cb -and (Val $cb) -notlike '*نوع دوم*' -and $note -like '*type2*') { Stop 4 "«نوع صورتحساب» changed back to '$(Val $cb)' - not saved." 'recheck' }
  if ($jd -and $note -like 'date*' -and (Val $baseE) -notlike "*$jd*") { Stop 4 "مبنای تاریخ changed back to '$(Val $baseE)' - not saved." 'recheck' }
  $sv = Btn $form '*ذخیره اطلاعات*' '*ارسال*'; if (-not $sv) { Stop 4 '«ذخیره اطلاعات F9» not found.' 'save' }
  Press $sv
  $ask = WaitFor 20 { $x = FindSaved; if ($x) { $x } else { $m = FindMsg; if ($m -and (Nm $m) -notlike '*تبدیل فاکتور*') { $m } } } 300
  if (-not $ask) { Log 'Windows now:'; foreach ($w in (SubWins)) { Log ("  window '{0}' cls={1}" -f (Nm $w), $w.Current.ClassName) }; Stop 4 "no message after save (مبنا $mabna)." 'save' }
  $txt = (All $ask | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { Nm $_ }) -join ' '
  if ($txt -notlike '*ذخیره شد*') { $txt = ((All $ask | ForEach-Object { (Nm $_) + ' ' + (Val $_) }) -join ' ').Trim() }   # text may sit in a Pane/Edit, not a Text element
  if ($txt -notlike '*ذخیره شد*') {   # Sekan Tax's «توجه» box hides its text from UIA: recognise it by its two buttons «بله» + «خیر»
    $yb = Btn $ask 'بله'; $nb0 = Btn $ask '*خیر*'
    if ($yb -and $nb0 -and @(All $ask | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and (Nm $_) }).Count -le 3) { Log "Save message text not readable - matched by «بله/خیر» buttons (title '$(Nm $ask)')."; $txt = 'ذخیره شد (by buttons)' }
    else { Log "Message: $txt"; Log 'Message elements:'; Dump $ask; Stop 4 "save did not succeed (مبنا $mabna)." 'save' } }
  $no = Btn $ask '*خیر*'; Log "Save message: $txt"
  if (-not $no) { Log 'Message elements:'; Dump $ask; Stop 4 '«خیر» button not found on the save message.' 'save' }
  Press $no
  if (-not (WaitFor 2 { -not (Alive $ask) } 250)) { Front $ask; [void](Mouse $no) }
  if (-not (WaitFor 2 { -not (Alive $ask) } 250)) { try { $no.SetFocus() } catch {}; Start-Sleep -Milliseconds 150; Keys(' ') }   # Space on the focused «خیر» only
  if (-not (WaitFor 4 { -not (Alive $ask) } 300)) { Log 'Message elements:'; Dump $ask; Stop 4 '«خیر» did not close the message.' 'save' }
  if (-not (WaitFor 10 { -not (FindWin 'صورتحساب') } 400)) { Stop 4 "«صورتحساب» still open (مبنا $mabna)." 'check' }
  Start-Sleep -Milliseconds 500
  $n++; $sk2 = 0; Row $mabna 'ok' $note; Log ("Converted {0} (مبنا {1}) in {2:0}s." -f $n, $mabna, ((Get-Date) - $t0).TotalSeconds)
  if ($Test) { Log "TEST: one row converted and saved (مبنا $mabna) - check it in «لیست صورتحساب ها»."; break }
}
Log "Done: $n converted, $skip skipped."; Log '=== End (code 0) ==='; exit 0
