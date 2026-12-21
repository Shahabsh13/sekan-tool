# Sekan Tax auto-send. Works on the دفتر that is open in Sekan Tax (اتصال به مودیان سکان).
# -Test : only filters «نامشخص» and reports what it would send. Without -Test it sends them.
param([switch]$Test)
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$ErrorActionPreference = 'Stop'
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'taxsend.log'
function Log($s) { $line = "{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $s; Add-Content -Path $Log -Value $line -Encoding UTF8; Write-Host $line }
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]
$True_ = [System.Windows.Automation.Condition]::TrueCondition
$TW = [System.Windows.Automation.TreeWalker]::ControlViewWalker
# walk the window but never inside the grid (reading the big grid freezes Sekan Tax)
function All($e) { $o = New-Object System.Collections.Generic.List[object]; $st = New-Object System.Collections.Stack; $st.Push($e)
  while ($st.Count -and $o.Count -lt 3000) { $x = $st.Pop(); $o.Add($x)
    if ($x.Current.ControlType.ProgrammaticName -match 'Table|DataGrid' -and $x -ne $e) { continue }
    $c = $TW.GetFirstChild($x); while ($c -ne $null) { $st.Push($c); $c = $TW.GetNextSibling($c) } }
  return $o }
function ByName($e, $n) { return (All $e | Where-Object { $_.Current.Name -eq $n } | Select-Object -First 1) }
Add-Type 'using System; using System.Runtime.InteropServices; public class M { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y); [DllImport("user32.dll")] public static extern void mouse_event(int f,int x,int y,int d,int e); [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h); }'
function ClickAt($x, $y) { [void][M]::SetCursorPos([int]$x, [int]$y); Start-Sleep -Milliseconds 150; [M]::mouse_event(2,0,0,0,0); [M]::mouse_event(4,0,0,0,0); Start-Sleep -Milliseconds 400 }
function Mouse($e) { $r = $e.Current.BoundingRectangle; ClickAt ($r.X + $r.Width/2) ($r.Y + $r.Height/2) }
function Press($b) { try { $b.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { Mouse $b } }
function Rect($e) { return $e.Current.BoundingRectangle }

# 1) Sekan Tax window
$p = Get-Process SokanTax -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $p) { Log 'Sekan Tax is not open - nothing done.'; exit 2 }
$ws = @($AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))))
Log ("windows: " + (($ws | ForEach-Object { "'" + $_.Current.Name + "' " + (Rect $_).Width + 'x' + (Rect $_).Height }) -join ' ; '))
$win = $ws | Where-Object { $_.Current.Name -like '*مودیان*' } | Select-Object -First 1
if (-not $win) { $win = $ws | Sort-Object { (Rect $_).Width * (Rect $_).Height } -Descending | Select-Object -First 1 }
if (-not $win) { Log 'Sekan Tax window not found.'; exit 2 }
try { $wp = $win.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern); if ($wp.Current.WindowVisualState -eq 'Minimized') { $wp.SetWindowVisualState('Maximized'); Log 'Restored minimized Sekan Tax window.'; Start-Sleep 2 } } catch { Log "restore: $($_.Exception.Message)" }
$els = All $win; Log "elements: $($els.Count)"
$book = ($els | Where-Object { $_.Current.Name -like 'دفتر مالی منتخب*' } | Select-Object -First 1)
Log ("Sekan Tax: " + $(if ($book) { $book.Current.Name } else { '?' }) + $(if ($Test) { '  [TEST]' } else { '' }))

if ($Test) { try {
  $cred = Import-Clixml (Join-Path $Dir 'reader.xml'); $pw = $cred.GetNetworkCredential().Password
  $srv = 'localhost\SOKANEXPRESS'
  $cn = New-Object System.Data.SqlClient.SqlConnection "Server=$srv;Database=master;User ID=$($cred.UserName);Password=$pw;Connect Timeout=10"; $cn.Open()
  $c = $cn.CreateCommand(); $c.CommandText = "SELECT name FROM sys.databases WHERE database_id>4 AND HAS_DBACCESS(name)=1"; $rd = $c.ExecuteReader(); $dbs = @(); while ($rd.Read()) { $dbs += $rd.GetString(0) }; $rd.Close()
  foreach ($db in $dbs) { try { $cn.ChangeDatabase($db)
    $c.CommandText = "IF OBJECT_ID('STInvoices') IS NOT NULL SELECT ISNULL(State,'<null>') + '=' + CAST(COUNT(*) AS varchar(10)) FROM STInvoices GROUP BY State"; $rd = $c.ExecuteReader(); $st = @(); while ($rd.Read()) { $st += $rd.GetString(0) }; $rd.Close()
    if ($st) { Log "sql $db : $($st -join ', ')"
      $c.CommandText = "SELECT TOP 5 CAST(STInvoiceID AS varchar(20)) + ' f' + CAST(FactorNumber AS varchar(20)) + ' ' + ISNULL(State,'<null>') + ' ' + LEFT(ISNULL(Errors,''),80) FROM STInvoices WHERE ISNULL(State,'') NOT IN ('SUCCESS') ORDER BY STInvoiceID DESC"; $rd = $c.ExecuteReader(); while ($rd.Read()) { Log "    $($rd.GetString(0))" }; $rd.Close() } } catch { Log "sql $db : $($_.Exception.Message)" } }
  $cn.Close() } catch { Log "sql: $($_.Exception.Message)" } }

# 2) go to «لیست صورتحساب ها» page if needed
$send = ByName $win 'ارسال ردیف های منتخب'
if (-not $send) {
  $menu = All $win | Where-Object { $_.Current.Name.Trim() -eq 'لیست صورتحساب ها' } | Sort-Object { (Rect $_).X } -Descending | Select-Object -First 1
  if ($menu) { $pt = Rect $menu
    Add-Type 'using System; using System.Runtime.InteropServices; public class M { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y); [DllImport("user32.dll")] public static extern void mouse_event(int f,int x,int y,int d,int e); }' -ErrorAction SilentlyContinue
    [M]::SetCursorPos([int]($pt.X + $pt.Width/2), [int]($pt.Y + $pt.Height/2)); [M]::mouse_event(2,0,0,0,0); [M]::mouse_event(4,0,0,0,0); Start-Sleep 3 }
  $send = ByName $win 'ارسال ردیف های منتخب'
  if (-not $send) { Log 'Could not open «لیست صورتحساب ها».'; exit 3 }
}

# 3) filter: آخرین وضعیت = نامشخص, then search
try { [void][M]::SetForegroundWindow([IntPtr]$win.Current.NativeWindowHandle) } catch {}; Start-Sleep 1
$chk = ByName $win 'آخرین وضعیت :'
function ClickChk { $r = $chk.Current.BoundingRectangle; ClickAt ($r.X + $r.Width - 12) ($r.Y + $r.Height/2) }
$chkTries = 0
:filter while ($true) {
if ($chkTries -eq 0) { try { $tp = $chk.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern); if ($tp.Current.ToggleState -ne 'On') { $tp.Toggle() } } catch { ClickChk } }
$cy = (Rect $chk).Y
$combo = All $win | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.ComboBox' -and [math]::Abs((Rect $_).Y - $cy) -lt 15 } | Select-Object -First 1
if (-not $combo) { Log 'Status filter not found.'; exit 3 }
$ec = $null; try { $ec = $combo.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern); $ec.Expand() } catch { Mouse $combo }; Start-Sleep -Milliseconds 800
$item = All $combo | Where-Object { $_.Current.Name -like '*نامشخص*' } | Select-Object -First 1
if (-not $item) { foreach ($w in $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id)))) { if ($w -eq $win) { continue }; $item = All $w | Where-Object { $_.Current.Name -like '*نامشخص*' } | Select-Object -First 1; if ($item) { break } } }
if (-not $item) { try { $ec.Collapse() } catch {}; Log 'Item «نامشخص» not in the status list.'; exit 3 }
try { $item.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select() } catch { Mouse $item }; try { $ec.Collapse() } catch {}
$cv = ''; try { $cv = $combo.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value } catch { $cv = ($combo.FindAll($TS::Children, $True_) | ForEach-Object { $_.Current.Name }) -join '/' }
Log "status filter now: '$cv'"
if ($cv -notmatch 'نامشخص') { Mouse $combo; Start-Sleep -Milliseconds 800
  foreach ($w in $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id)))) { $it = All $w | Where-Object { $_.Current.Name -like '*نامشخص*' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.ListItem' } | Select-Object -First 1; if ($it) { Mouse $it; break } }
  try { $cv = $combo.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value } catch {}; Log "status filter after mouse: '$cv'" }
Start-Sleep -Milliseconds 500
$search = All $win | Where-Object { $_.Current.ClassName -like '*BUTTON*' -and -not $_.Current.Name -and (Rect $_).Height -gt 120 } | Select-Object -First 1
if (-not $search) { Log 'Search button not found.'; exit 3 }
Press $search; Start-Sleep 3

# 4) read the grid: every row must be «نامشخص»
$grid = All $win | Where-Object { $_.Current.Name -eq 'DataGridView' } | Select-Object -First 1
$rows = @($grid.FindAll($TS::Children, $True_) | Where-Object { $_.Current.Name -like 'Row*' -or $_.Current.ControlType.ProgrammaticName -match 'DataItem|Custom' } | Where-Object { $_.Current.Name -notlike '*Header*' -and $_.Current.Name -ne 'Top Row' })
if ($rows.Count -eq 0) { Log 'Nothing to send (no «نامشخص»).'; exit 0 }
if ($rows.Count -gt 60) { Log "Stopped: $($rows.Count) rows after filter - too many, check by hand."; exit 4 }
$bad = 0; $list = @()
foreach ($r in $rows) {
  $vals = @($r.FindAll($TS::Children, $True_) | ForEach-Object { $v = ''; try { $v = $_.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value } catch { $v = $_.Current.Name }; $v })
  $txt = ($vals -join ' | '); if ($txt -notmatch 'نامشخص') { $bad++ }; $list += $txt }
$list | ForEach-Object { Log "  row: $_" }
if ($bad) { Log "Stopped: $bad row(s) are not «نامشخص» - filter did not work, nothing sent."; exit 4 }
break }
if ($Test) { Log "TEST ok: would send $($rows.Count) row(s)."; exit 0 }

# 5) select all (✓ = right-most small button on the send row), send, answer the message
$sy = (Rect $send).Y
$tick = All $win | Where-Object { $_.Current.ClassName -like '*BUTTON*' -and -not $_.Current.Name -and [math]::Abs((Rect $_).Y - $sy) -lt 10 -and (Rect $_).Width -lt 80 } | Sort-Object { (Rect $_).X } -Descending | Select-Object -First 1
Press $tick; Start-Sleep 1
Press $send
$end = (Get-Date).AddMinutes(5); $done = $false
while ((Get-Date) -lt $end -and -not $done) {
  Start-Sleep 2
  $dlg = $AE::RootElement.FindAll($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ProcessIdProperty, $p.Id))) | Where-Object { $_.Current.ClassName -eq '#32770' } | Select-Object -First 1
  if ($dlg) { $t = (All $dlg | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Text' } | ForEach-Object { $_.Current.Name }) -join ' '
    Log "Message: $t"
    $ok = All $dlg | Where-Object { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and $_.Current.Name -match '^(OK|Yes|بله|تایید|تأیید|قبول)$' } | Select-Object -First 1
    if ($ok) { Press $ok } ; $done = $true }
}
if (-not $done) { Log 'No message after 5 minutes.' }
Log "Sent $($rows.Count) row(s)."
