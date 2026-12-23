# Sekan assistant window
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'; $Folder = 'C:\Sokan\TempFiles'

Add-Type 'using System; using System.Runtime.InteropServices; public class W { [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int i); [DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr h, int i, int v); }'
$PC = New-Object System.Globalization.PersianCalendar
$MN = @('فروردین','اردیبهشت','خرداد','تیر','مرداد','شهریور','مهر','آبان','آذر','دی','بهمن','اسفند')
function EnDig($t) { $o = ''; foreach ($c in $t.ToCharArray()) { $i = [int]$c; if ($i -ge 0x6F0 -and $i -le 0x6F9) { $o += [char]($i - 0x6F0 + 48) } elseif ($i -ge 0x660 -and $i -le 0x669) { $o += [char]($i - 0x660 + 48) } else { $o += $c } }; return $o }
function IsProd($n) { return ($n -like '*MixBuildFrmBuild*') }
function DayOf($f) { $nm = [IO.Path]::GetFileName($f)
  if (IsProd $nm) { $n = EnDig ([IO.Path]::GetFileNameWithoutExtension($f)); $m = [regex]::Match($n, '_(\d{1,2})(' + ($MN -join '|') + ')_'); if (-not $m.Success) { return '?' }
    $d = [int]$m.Groups[1].Value; $mo = [array]::IndexOf($MN, $m.Groups[2].Value) + 1; $now = Get-Date; $y = $PC.GetYear($now)
    if ($mo -gt $PC.GetMonth($now) -or ($mo -eq $PC.GetMonth($now) -and $d -gt $PC.GetDayOfMonth($now))) { $y-- }
    return ('{0:0000}/{1:00}/{2:00}' -f $y, $mo, $d) }
  $t = [IO.File]::ReadAllText($f); $m = [regex]::Match($t, '<datefactor>(\d{4}-\d{2}-\d{2})'); if (-not $m.Success) { return '?' }
  $g = [datetime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd', $null); return ('{0:0000}/{1:00}/{2:00}' -f $PC.GetYear($g), $PC.GetMonth($g), $PC.GetDayOfMonth($g)) }
function FileAmt($f) { try { $t = [IO.File]::ReadAllText($f); $s = [decimal]0; $ci = [Globalization.CultureInfo]::InvariantCulture
    foreach ($m in [regex]::Matches($t, '<Aghlam>[\s\S]*?</Aghlam>')) { foreach ($tag in 'jamT', 'JamMaliat') { $j = [regex]::Match($m.Value, "<$tag>([\d.]+)</$tag>"); if ($j.Success) { $s += [decimal]::Parse($j.Groups[1].Value, $ci) } } }
    return [math]::Round($s) } catch { return 0 } }
function Money($v) { return ('{0:N0}' -f [decimal]$v) }
function Grid($title, $head, $cols, $rows, $okText) {   # returns $true when OK pressed
  $d = New-Object Windows.Forms.Form; $d.Text = $title; $d.RightToLeft = 'Yes'; $d.RightToLeftLayout = $true; $d.Size = New-Object Drawing.Size(620, 460); $d.StartPosition = 'CenterScreen'; $d.TopMost = $true; $d.Font = New-Object Drawing.Font('Tahoma', 9)
  $l = New-Object Windows.Forms.Label; $l.Text = $head; $l.SetBounds(10, 8, 585, 40); $d.Controls.Add($l)
  $g = New-Object Windows.Forms.DataGridView; $g.SetBounds(10, 50, 585, 320); $g.ReadOnly = $true; $g.AllowUserToAddRows = $false; $g.RowHeadersVisible = $false; $g.AutoSizeColumnsMode = 'Fill'; $g.RightToLeft = 'Yes'
  foreach ($c in $cols) { [void]$g.Columns.Add($c, $c) }
  foreach ($r in $rows) { $i = $g.Rows.Add([object[]]$r); if ($r[0] -eq 'جمع') { $g.Rows[$i].DefaultCellStyle.Font = New-Object Drawing.Font('Tahoma', 9, [Drawing.FontStyle]::Bold); $g.Rows[$i].DefaultCellStyle.BackColor = 'LightYellow' } }
  $d.Controls.Add($g)
  $ok = New-Object Windows.Forms.Button; $ok.Text = $okText; $ok.SetBounds(10, 380, 140, 32); $ok.DialogResult = 'OK'; $d.Controls.Add($ok); $d.AcceptButton = $ok
  if ($okText -ne 'بستن') { $no = New-Object Windows.Forms.Button; $no.Text = 'انصراف'; $no.SetBounds(160, 380, 100, 32); $no.DialogResult = 'Cancel'; $d.Controls.Add($no) }
  if ($script:extraBtn) { $d.Controls.Add($script:extraBtn) }
  return ($d.ShowDialog() -eq 'OK') }
function Preview($mode) {
  $h = Join-Path $Folder '_hold'; if (Test-Path $h) { Get-ChildItem $h -Filter *.Foxml | ForEach-Object { Move-Item $_.FullName -Destination $Folder -Force } }
  $fs = @(Get-ChildItem $Folder -Filter *.Foxml -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*Kharid*' })
  if ($mode -eq 'sales') { $fs = @($fs | Where-Object { -not (IsProd $_.Name) }) } elseif ($mode -eq 'prod') { $fs = @($fs | Where-Object { IsProd $_.Name }) }
  if ($fs.Count -eq 0) { [Windows.Forms.MessageBox]::Show('فایل موقتی برای این کار نیست.', 'دستیار سکان') | Out-Null; return $false }
  $by = @{}; foreach ($f in $fs) { $d = DayOf $f.FullName; if (-not $by[$d]) { $by[$d] = @{ p = 0; s = 0; a = [decimal]0 } }
    if (IsProd $f.Name) { $by[$d].p++ } else { $by[$d].s++; $by[$d].a += FileAmt $f.FullName } }
  $rows = @(); $tp = 0; $ts = 0; $ta = [decimal]0
  foreach ($d in ($by.Keys | Sort-Object)) { $x = $by[$d]; $rows += ,@($d, $x.p, $x.s, (Money $x.a)); $tp += $x.p; $ts += $x.s; $ta += $x.a }
  $rows += ,@('جمع', $tp, $ts, (Money $ta))
  $script:extraBtn = $null
  return (Grid 'پیش‌نمایش' "این فایل‌ها ثبت می‌شن (روزها از قدیم به جدید). اگه درسته، «شروع» رو بزن." @('روز', 'تولید', 'فاکتور فروش', 'جمع فروش (ریال)') $rows 'شروع') }
function Report {
  $rc = Join-Path $Dir 'run.csv'; if (-not (Test-Path $rc)) { return }
  $data = @(Import-Csv $rc -Encoding UTF8); if ($data.Count -eq 0) { return }
  $by = @{}; foreach ($r in $data) { $d = $r.day; if (-not $by[$d]) { $by[$d] = @{ p = 0; s = 0; a = [decimal]0; n = 0 } }
    if ($r.status -eq 'neg') { $by[$d].n++ } elseif ($r.kind -eq 'prod') { $by[$d].p++ } else { $by[$d].s++; $by[$d].a += [decimal]$r.amount } }
  $rows = @(); $tp = 0; $ts = 0; $ta = [decimal]0; $tn = 0
  foreach ($d in ($by.Keys | Sort-Object)) { $x = $by[$d]; $rows += ,@($d, $x.p, $x.s, (Money $x.a), $x.n); $tp += $x.p; $ts += $x.s; $ta += $x.a; $tn += $x.n }
  $rows += ,@('جمع', $tp, $ts, (Money $ta), $tn)
  $left = @(Get-ChildItem $Folder -Filter *.Foxml -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*Kharid*' }).Count
  $out = Join-Path $Dir ('report_{0:yyyyMMdd_HHmm}.csv' -f (Get-Date))
  $lines = @('روز,تولید,فاکتور فروش,جمع فروش (ریال),منفی') + ($rows | ForEach-Object { '{0},{1},{2},"{3}",{4}' -f $_[0], $_[1], $_[2], $_[3], $_[4] })
  [IO.File]::WriteAllLines($out, $lines, (New-Object Text.UTF8Encoding($true)))
  $b = New-Object Windows.Forms.Button; $b.Text = 'باز کردن در اکسل'; $b.SetBounds(160, 380, 140, 32); $b.Add_Click({ Start-Process $out }.GetNewClosure()); $script:extraBtn = $b
  [void](Grid 'گزارش' "ثبت شد: $tp تولید، $ts فاکتور فروش.  ثبت‌نشده در پوشه: $left فایل." @('روز', 'تولید', 'فاکتور فروش', 'جمع فروش (ریال)', 'منفی') $rows 'بستن'); $script:extraBtn = $null }
# on-screen banner while running (click-through, always on top, bottom-left)
$ban = New-Object Windows.Forms.Form; $ban.FormBorderStyle = 'None'; $ban.ShowInTaskbar = $false; $ban.TopMost = $true; $ban.BackColor = 'DarkOrange'; $ban.Opacity = 0.9; $ban.StartPosition = 'Manual'
$ban.Size = New-Object Drawing.Size(430, 34); $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea; $ban.Location = New-Object Drawing.Point(($wa.Left + 8), ($wa.Bottom - 42))
$bl = New-Object Windows.Forms.Label; $bl.Dock = 'Fill'; $bl.TextAlign = 'MiddleCenter'; $bl.ForeColor = 'White'; $bl.Font = New-Object Drawing.Font('Tahoma', 10, [Drawing.FontStyle]::Bold); $bl.RightToLeft = 'Yes'
$bl.Text = 'دستیار سکان در حال کار است — به ماوس و کیبورد دست نزن'; $ban.Controls.Add($bl)
$ban.Add_Shown({ $hh = $ban.Handle; [void][W]::SetWindowLong($hh, -20, ([W]::GetWindowLong($hh, -20) -bor 0x20 -bor 0x80000 -bor 0x80 -bor 0x8000000)) })
$f = New-Object Windows.Forms.Form; $f.Text = 'دستیار سکان'; $f.RightToLeft = 'Yes'; $f.RightToLeftLayout = $true
$f.Size = New-Object Drawing.Size(560, 560); $f.StartPosition = 'CenterScreen'; $f.Font = New-Object Drawing.Font('Tahoma', 9); $f.TopMost = $true
$g = New-Object Windows.Forms.GroupBox; $g.Text = 'کار'; $g.SetBounds(10, 10, 525, 150); $f.Controls.Add($g)
$modes = @(@('sales', 'فقط فروش'), @('salesprod', 'فروش و تولید (روزبه‌روز: اول فروش، بعد تولید)'), @('prod', 'فقط تولید'), @('moodian', 'فروش با مودیان (به‌زودی)'))
$rb = @{}; $y = 22
foreach ($m in $modes) { $r = New-Object Windows.Forms.RadioButton; $r.Text = $m[1]; $r.SetBounds(10, $y, 500, 24); $r.Tag = $m[0]; if ($m[0] -eq 'moodian') { $r.Enabled = $false }; $g.Controls.Add($r); $rb[$m[0]] = $r; $y += 28 }
$rb['sales'].Checked = $true
$test = New-Object Windows.Forms.CheckBox; $test.Text = 'تست: فقط یک فایل (با ثبت)'; $test.SetBounds(10, 168, 300, 24); $f.Controls.Add($test)
$neg = New-Object Windows.Forms.CheckBox; $neg.Text = 'اگه کالای مصرفی منفی شد، متوقف شو'; $neg.SetBounds(270, 168, 265, 24); $f.Controls.Add($neg)
$hint = New-Object Windows.Forms.Label; $hint.Text = 'سکان باز باشد (فرم‌ها را خودش باز و بسته می‌کند). موقع کار به ماوس و کیبورد دست نزن.'; $hint.SetBounds(10, 194, 525, 20); $hint.ForeColor = 'DimGray'; $f.Controls.Add($hint)
$start = New-Object Windows.Forms.Button; $start.Text = 'شروع'; $start.SetBounds(10, 218, 120, 32); $f.Controls.Add($start)
$stop = New-Object Windows.Forms.Button; $stop.Text = 'توقف'; $stop.SetBounds(140, 218, 120, 32); $stop.Enabled = $false; $f.Controls.Add($stop)
$open = New-Object Windows.Forms.Button; $open.Text = 'باز کردن لاگ'; $open.SetBounds(270, 218, 120, 32); $f.Controls.Add($open)
$st = New-Object Windows.Forms.Label; $st.Text = 'آماده'; $st.SetBounds(400, 226, 135, 20); $f.Controls.Add($st)
$box = New-Object Windows.Forms.TextBox; $box.Multiline = $true; $box.ScrollBars = 'Vertical'; $box.ReadOnly = $true; $box.RightToLeft = 'No'; $box.SetBounds(10, 258, 525, 250); $box.Font = New-Object Drawing.Font('Consolas', 9); $f.Controls.Add($box)
$script:proc = $null; $script:pos = 0
$timer = New-Object Windows.Forms.Timer; $timer.Interval = 1000
$timer.Add_Tick({
  if (Test-Path $Log) { $fs = [IO.File]::Open($Log, 'Open', 'Read', 'ReadWrite'); if ($fs.Length -lt $script:pos) { $script:pos = 0 }; [void]$fs.Seek($script:pos, 'Begin'); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $t = $sr.ReadToEnd(); $script:pos = $fs.Position; $sr.Close()
    if ($t) { $box.AppendText(($t -replace "(?<!\r)\n", "`r`n")) } }
  if ($script:proc -and $script:proc.HasExited) { $c = $script:proc.ExitCode; $script:proc = $null; $start.Enabled = $true; $stop.Enabled = $false; $f.WindowState = 'Normal'; $f.TopMost = $true; $f.Activate()
    $ban.Hide(); $st.Text = $(if ($c -eq 0) { 'تمام شد ✓' } else { "متوقف شد (کد $c)" }); [System.Media.SystemSounds]::Asterisk.Play(); Report } })
$start.Add_Click({
  $mode = ($rb.Values | Where-Object { $_.Checked } | Select-Object -First 1).Tag
  if (-not (Preview $mode)) { return }
  if (Test-Path $Log) { $script:pos = (Get-Item $Log).Length } else { $script:pos = 0 }; $box.Clear()
  $a = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSScriptRoot\SekanRun.ps1`" -Mode $mode"; if ($test.Checked) { $a += ' -Test' }; if ($neg.Checked) { $a += ' -NegStop' }
  $script:proc = Start-Process powershell.exe -ArgumentList $a -PassThru -WindowStyle Hidden
  $start.Enabled = $false; $stop.Enabled = $true; $st.Text = 'در حال کار…'; $f.TopMost = $false; $f.WindowState = 'Minimized'; $ban.Show() })
$stop.Add_Click({
  if ($script:proc) { & taskkill.exe /PID $script:proc.Id /T /F | Out-Null }
  $h = Join-Path $Folder '_hold'; if (Test-Path $h) { Get-ChildItem $h -Filter *.Foxml | ForEach-Object { Move-Item $_.FullName -Destination $Folder -Force } }
  Add-Content -Path $Log -Value ("{0:yyyy-MM-dd HH:mm:ss} Stopped by user." -f (Get-Date)) -Encoding UTF8; $ban.Hide() })
$open.Add_Click({ if (Test-Path $Log) { Start-Process notepad.exe $Log } })
$nb = New-Object Windows.Forms.Button; $nb.Text = 'منفی‌ها'; $nb.SetBounds(400, 218, 80, 32); $f.Controls.Add($nb); $st.SetBounds(485, 226, 60, 20)
$nb.Add_Click({ $nl = Join-Path $Dir 'negative.log'; if (Test-Path $nl) { Start-Process notepad.exe $nl } else { [Windows.Forms.MessageBox]::Show('هنوز منفی‌ای ثبت نشده.') } })
$timer.Start(); [void]$f.ShowDialog()
