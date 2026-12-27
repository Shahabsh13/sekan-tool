# Sekan assistant window
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
$Dir = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge'
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
$Log = Join-Path $Dir 'import.log'; $Folder = 'C:\Sokan\TempFiles'

Add-Type 'using System; using System.Runtime.InteropServices; public class W { [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int i); [DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr h, int i, int v); [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int k); }'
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
function Dur($ts) { return ('{0:00}:{1:00}:{2:00}' -f [int][math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds) }
function Report($dur) {
  $rc = Join-Path $Dir 'run.csv'; if (-not (Test-Path $rc)) { return }
  $data = @(Import-Csv $rc -Encoding UTF8)   # empty run (stopped early) still shows the report with zeros
  $by = @{}; foreach ($r in $data) { $d = $r.day; if (-not $by[$d]) { $by[$d] = @{ p = 0; s = 0; a = [decimal]0; n = 0 } }
    if ($r.status -eq 'neg') { $by[$d].n++ } elseif ($r.kind -eq 'prod') { $by[$d].p++ } else { $by[$d].s++; $by[$d].a += [decimal]$r.amount } }
  $rows = @(); $tp = 0; $ts = 0; $ta = [decimal]0; $tn = 0
  foreach ($d in ($by.Keys | Sort-Object)) { $x = $by[$d]; $rows += ,@($d, $x.p, $x.s, (Money $x.a), $x.n); $tp += $x.p; $ts += $x.s; $ta += $x.a; $tn += $x.n }
  $rows += ,@('جمع', $tp, $ts, (Money $ta), $tn)
  $left = @(Get-ChildItem $Folder -Filter *.Foxml -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*Kharid*' }).Count
  $out = Join-Path $Dir ('report_{0:yyyyMMdd_HHmm}.csv' -f (Get-Date))
  $lines = @('روز,تولید,فاکتور فروش,جمع فروش (ریال),منفی') + ($rows | ForEach-Object { '{0},{1},{2},"{3}",{4}' -f $_[0], $_[1], $_[2], $_[3], $_[4] }) + @("مدت اجرا,$dur")
  [IO.File]::WriteAllLines($out, $lines, (New-Object Text.UTF8Encoding($true)))
  $b = New-Object Windows.Forms.Button; $b.Text = 'باز کردن در اکسل'; $b.SetBounds(160, 380, 140, 32); $b.Add_Click({ Start-Process $out }.GetNewClosure()); $script:extraBtn = $b
  [void](Grid 'گزارش' "ثبت شد: $tp تولید، $ts فاکتور فروش.  ثبت‌نشده در پوشه: $left فایل.   مدت اجرا: $dur" @('روز', 'تولید', 'فاکتور فروش', 'جمع فروش (ریال)', 'منفی') $rows 'بستن'); $script:extraBtn = $null }
function TaxReport($dur, $c) {   # Sekan Tax: rows of this run from taxconvert.csv (also after a manual stop)
  $tc = Join-Path $Dir 'taxconvert.csv'; $rows = @(); $ok = 0; $sk = 0; $from = $script:t0.AddSeconds(-60)
  if (Test-Path $tc) { foreach ($ln in [IO.File]::ReadAllLines($tc, [Text.Encoding]::UTF8)) { $x = $ln -split ',', 4; if ($x.Count -lt 3) { continue }
      $t = [datetime]::MinValue; if (-not [datetime]::TryParseExact($x[0], 'yyyy-MM-dd HH:mm', $null, 'None', [ref]$t) -or $t -lt $from) { continue }
      $nt = $(if ($x.Count -gt 3) { $x[3].Trim('"') } else { '' })
      if ($x[2] -eq 'ok') { $ok++; $stt = 'ذخیره شد' } else { $sk++; $stt = 'رد شد' }
      $nt = $nt -replace 'type2', 'نوع دوم' -replace '^date', 'تاریخ'
      $rows += ,@(($rows.Count + 1), $x[1], $stt, $nt, $x[0].Substring(11)) } }
  $why = $(if ($c -eq 0) { 'تمام شد' } elseif ($script:userStop) { 'دستی متوقف شد' } else { "متوقف شد (کد $c)" })
  if ($c -ne 0 -and -not $script:userStop -and (Test-Path $Log)) { $m = @(Select-String -Path $Log -Pattern 'Stopped: ' -Encoding UTF8 | Select-Object -Last 1); if ($m) { $why += ' — ' + ($m[0].Line -replace '^.*Stopped: ', '') } }
  $out = Join-Path $Dir ('report_tax_{0:yyyyMMdd_HHmm}.csv' -f (Get-Date))
  $lines = @('ردیف,شماره مبنا,وضعیت,توضیح,ساعت') + ($rows | ForEach-Object { '{0},{1},{2},"{3}",{4}' -f $_[0], $_[1], $_[2], $_[3], $_[4] }) + @("ذخیره شد,$ok", "رد شد,$sk", "وضعیت,$why", "مدت اجرا,$dur")
  [IO.File]::WriteAllLines($out, $lines, (New-Object Text.UTF8Encoding($true)))
  $b = New-Object Windows.Forms.Button; $b.Text = 'باز کردن در اکسل'; $b.SetBounds(160, 380, 140, 32); $b.Add_Click({ Start-Process $out }.GetNewClosure()); $script:extraBtn = $b
  [void](Grid 'گزارش سکان تکس' "سکان تکس: $why.`nذخیره شد: $ok صورتحساب، رد شد: $sk.   مدت اجرا: $dur" @('ردیف', 'شماره مبنا', 'وضعیت', 'توضیح', 'ساعت') $rows 'بستن'); $script:extraBtn = $null }
# on-screen banner while running (click-through, always on top, bottom-left)
$ban = New-Object Windows.Forms.Form; $ban.FormBorderStyle = 'None'; $ban.ShowInTaskbar = $false; $ban.TopMost = $true; $ban.BackColor = 'DarkOrange'; $ban.Opacity = 0.9; $ban.StartPosition = 'Manual'
$ban.Size = New-Object Drawing.Size(560, 34); $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea; $ban.Location = New-Object Drawing.Point(($wa.Left + 8), ($wa.Bottom - 42))
$bl = New-Object Windows.Forms.Label; $bl.Dock = 'Fill'; $bl.TextAlign = 'MiddleCenter'; $bl.ForeColor = 'White'; $bl.Font = New-Object Drawing.Font('Tahoma', 10, [Drawing.FontStyle]::Bold); $bl.RightToLeft = 'Yes'
$bl.Text = 'دستیار سکان در حال کار است — دست نزن.  توقف: Ctrl+Shift+Q'; $ban.Controls.Add($bl)
$ban.Add_Shown({ $hh = $ban.Handle; [void][W]::SetWindowLong($hh, -20, ([W]::GetWindowLong($hh, -20) -bor 0x20 -bor 0x80000 -bor 0x80 -bor 0x8000000)) })
# ---------- window (styled) ----------
$fontName = $(if ((New-Object Drawing.Text.InstalledFontCollection).Families | Where-Object { $_.Name -eq 'Vazirmatn' }) { 'Vazirmatn' } else { 'Tahoma' })
function F($sz, $b = $false) { if ($b) { New-Object Drawing.Font($fontName, $sz, [Drawing.FontStyle]::Bold) } else { New-Object Drawing.Font($fontName, $sz) } }
$C = @{ bg = [Drawing.Color]::FromArgb(244, 246, 250); card = [Drawing.Color]::White; head = [Drawing.Color]::FromArgb(30, 64, 120); head2 = [Drawing.Color]::FromArgb(52, 101, 178)
  green = [Drawing.Color]::FromArgb(34, 154, 92); red = [Drawing.Color]::FromArgb(206, 57, 57); gray = [Drawing.Color]::FromArgb(96, 108, 128); line = [Drawing.Color]::FromArgb(222, 227, 235)
  sel = [Drawing.Color]::FromArgb(232, 240, 254); logbg = [Drawing.Color]::FromArgb(24, 28, 36) }
function FlatBtn($text, $color, $x, $y, $w, $h) { $b = New-Object Windows.Forms.Button; $b.Text = $text; $b.SetBounds($x, $y, $w, $h); $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 0
  $b.BackColor = $color; $b.ForeColor = 'White'; $b.Font = F 10 $true; $b.Cursor = 'Hand'; $b.Tag = $color
  $b.Add_EnabledChanged({ if ($this.Enabled) { $this.BackColor = $this.Tag; $this.ForeColor = 'White' } else { $this.BackColor = [Drawing.Color]::FromArgb(205, 210, 218); $this.ForeColor = [Drawing.Color]::FromArgb(130, 136, 146) } })
  $b.Add_MouseEnter({ if ($this.Enabled) { $this.BackColor = [Windows.Forms.ControlPaint]::Light($this.Tag, 0.25) } }); $b.Add_MouseLeave({ if ($this.Enabled) { $this.BackColor = $this.Tag } })
  $f.Controls.Add($b); return $b }
$f = New-Object Windows.Forms.Form; $f.Text = 'دستیار سکان'; $f.RightToLeft = 'Yes'; $f.RightToLeftLayout = $true; $f.BackColor = $C.bg
$f.ClientSize = New-Object Drawing.Size(600, 640); $f.StartPosition = 'CenterScreen'; $f.Font = F 9.5; $f.TopMost = $true; $f.FormBorderStyle = 'FixedSingle'; $f.MaximizeBox = $false
# header band (gradient)
$hd = New-Object Windows.Forms.Panel; $hd.SetBounds(0, 0, 600, 70); $f.Controls.Add($hd)
$hd.Add_Paint({ $r = $this.ClientRectangle; $br = New-Object Drawing.Drawing2D.LinearGradientBrush($r, $C.head, $C.head2, 0.0); $_.Graphics.FillRectangle($br, $r); $br.Dispose() })
$ht = New-Object Windows.Forms.Label; $ht.Text = 'دستیار سکان'; $ht.Font = F 16 $true; $ht.ForeColor = 'White'; $ht.BackColor = 'Transparent'; $ht.SetBounds(220, 8, 360, 34); $hd.Controls.Add($ht)
$hs = New-Object Windows.Forms.Label; $hs.Text = 'ثبت خودکار فایل‌های موقت و تبدیل صورتحساب در سکان تکس'; $hs.Font = F 9; $hs.ForeColor = [Drawing.Color]::FromArgb(205, 220, 245); $hs.BackColor = 'Transparent'; $hs.SetBounds(160, 42, 420, 20); $hd.Controls.Add($hs)
# status pill in the header
$st = New-Object Windows.Forms.Label; $st.Text = 'آماده'; $st.Font = F 9.5 $true; $st.ForeColor = 'White'; $st.TextAlign = 'MiddleCenter'; $st.SetBounds(20, 20, 130, 30); $st.BackColor = $C.gray; $hd.Controls.Add($st)
$st.Add_TextChanged({ $t = $this.Text; $this.BackColor = $(if ($t -like 'در حال*') { [Drawing.Color]::FromArgb(230, 140, 20) } elseif ($t -like 'تمام*') { $C.green } elseif ($t -like 'توقف*' -or $t -like 'متوقف*') { $C.red } else { $C.gray }) })
# mode cards
$mt = New-Object Windows.Forms.Label; $mt.Text = 'چه کاری انجام بدم؟'; $mt.Font = F 10.5 $true; $mt.ForeColor = $C.head; $mt.SetBounds(20, 82, 300, 24); $f.Controls.Add($mt)
$modes = @(@('sales', 'فقط فروش', 'فاکتورهای فروش از فایل موقت (F6)'), @('salesprod', 'فروش و تولید', 'روزبه‌روز: اول فروش، بعد تولید'), @('prod', 'فقط تولید', 'ترکیب و مونتاژ (Alt+F9)'), @('taxconvert', 'سکان تکس', 'تبدیل به صورتحساب، از ردیف انتخاب‌شده تا آخر'))
$rb = @{}; $cards = @(); $i = 0
foreach ($m in $modes) { $cx = 20 + ($i % 2) * 285; $cy = 110 + [math]::Floor($i / 2) * 62
  $pn = New-Object Windows.Forms.Panel; $pn.SetBounds($cx, $cy, 275, 54); $pn.BackColor = $C.card; $pn.Cursor = 'Hand'; $f.Controls.Add($pn)
  $pn.Add_Paint({ $col = $(if ($this.Tag.Checked) { $C.head2 } else { $C.line }); $pen = New-Object Drawing.Pen($col, $(if ($this.Tag.Checked) { 2 } else { 1 })); $_.Graphics.DrawRectangle($pen, 1, 1, $this.Width - 3, $this.Height - 3); $pen.Dispose() })
  $r = New-Object Windows.Forms.RadioButton; $r.Text = $m[1]; $r.Font = F 10.5 $true; $r.ForeColor = $C.head; $r.SetBounds(10, 5, 255, 24); $r.Tag = $m[0]; $r.BackColor = 'Transparent'; $pn.Controls.Add($r); $rb[$m[0]] = $r; $pn.Tag = $r
  $sd = New-Object Windows.Forms.Label; $sd.Text = $m[2]; $sd.Font = F 8.5; $sd.ForeColor = $C.gray; $sd.SetBounds(8, 29, 237, 20); $sd.BackColor = 'Transparent'; $pn.Controls.Add($sd)
  $sd.Tag = $r; $pn.Add_Click({ $this.Tag.Checked = $true }); $sd.Add_Click({ $this.Tag.Checked = $true })
  $r.AutoCheck = $false; $r.Add_Click({ $this.Checked = $true })   # each card is its own container, so keep only one mode ticked by hand
  $r.Add_CheckedChanged({ if ($this.Checked) { foreach ($o in $rb.Values) { if ($o -ne $this -and $o.Checked) { $o.Checked = $false } } }; foreach ($c in $cards) { $c.BackColor = $(if ($c.Tag.Checked) { $C.sel } else { $C.card }); $c.Invalidate() } })
  $cards += $pn; $i++ }
$rb['sales'].Checked = $true
# options
$test = New-Object Windows.Forms.CheckBox; $test.Text = 'تست: فقط یک فایل (با ثبت)'; $test.SetBounds(20, 240, 280, 24); $f.Controls.Add($test)
$neg = New-Object Windows.Forms.CheckBox; $neg.Text = 'اگه کالای مصرفی منفی شد، متوقف شو'; $neg.SetBounds(305, 240, 280, 24); $f.Controls.Add($neg)
$hint = New-Object Windows.Forms.Label; $hint.Text = 'سکان باز باشد؛ فرم‌ها را خودش باز و بسته می‌کند. موقع کار به ماوس و کیبورد دست نزن.'; $hint.SetBounds(20, 266, 560, 20); $hint.ForeColor = $C.gray; $hint.Font = F 8.5; $f.Controls.Add($hint)
# buttons
$start = FlatBtn '►  شروع' $C.green 20 294 150 40
$stop = FlatBtn '■  توقف' $C.red 180 294 150 40; $stop.Enabled = $false
$open = FlatBtn 'لاگ' $C.gray 340 294 115 40
$hk = New-Object Windows.Forms.Label; $hk.Text = 'میانبر توقف: Ctrl + Shift + Q   (حتی وقتی سکان جلوست)'; $hk.SetBounds(20, 340, 560, 22); $hk.ForeColor = $C.red; $hk.Font = F 9 $true; $f.Controls.Add($hk)
# log (dark, coloured lines)
$lt = New-Object Windows.Forms.Label; $lt.Text = 'گزارش لحظه‌ای'; $lt.Font = F 9.5 $true; $lt.ForeColor = $C.head; $lt.SetBounds(20, 366, 200, 22); $f.Controls.Add($lt)
$box = New-Object Windows.Forms.RichTextBox; $box.ReadOnly = $true; $box.RightToLeft = 'No'; $box.SetBounds(20, 390, 560, 232); $box.BackColor = $C.logbg; $box.ForeColor = [Drawing.Color]::FromArgb(210, 216, 226); $box.BorderStyle = 'None'; $box.Font = New-Object Drawing.Font('Consolas', 9.5); $box.DetectUrls = $false; $f.Controls.Add($box)
function AddLog($t) { foreach ($ln in ($t -split "\r?\n")) { if ($ln -eq '') { continue }
    $col = $(if ($ln -match 'Stopped|ERROR|did not') { [Drawing.Color]::FromArgb(255, 110, 110) } elseif ($ln -match 'WARN|AMOUNT|NEGATIVE') { [Drawing.Color]::FromArgb(255, 196, 90) } elseif ($ln -match 'Converted|Registered|Run time|Done|===') { [Drawing.Color]::FromArgb(110, 220, 150) } else { [Drawing.Color]::FromArgb(210, 216, 226) })
    $box.SelectionStart = $box.TextLength; $box.SelectionLength = 0; $box.SelectionColor = $col; $box.AppendText($ln + "`r`n") }; $box.ScrollToCaret() }
$script:proc = $null; $script:pos = 0
$timer = New-Object Windows.Forms.Timer; $timer.Interval = 1000
$timer.Add_Tick({
  if (Test-Path $Log) { $fs = [IO.File]::Open($Log, 'Open', 'Read', 'ReadWrite'); if ($fs.Length -lt $script:pos) { $script:pos = 0 }; [void]$fs.Seek($script:pos, 'Begin'); $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $t = $sr.ReadToEnd(); $script:pos = $fs.Position; $sr.Close()
    if ($t) { AddLog $t } }
  if ($script:proc -and $script:proc.HasExited) { $c = $script:proc.ExitCode; $script:proc = $null; $hot.Stop(); $dur = Dur ((Get-Date) - $script:t0)
    Add-Content -Path $Log -Value ("{0:yyyy-MM-dd HH:mm:ss} Run time: {1}" -f (Get-Date), $dur) -Encoding UTF8; $start.Enabled = $true; $stop.Enabled = $false; $f.WindowState = 'Normal'; $f.TopMost = $true; $f.Activate()
    $ban.Hide(); $st.Text = $(if ($c -eq 0) { "تمام ✓ $dur" } elseif ($script:userStop) { "توقف دستی $dur" } else { "توقف (کد $c) $dur" }); [System.Media.SystemSounds]::Asterisk.Play(); if ($script:mode -ne 'taxconvert') { Report $dur } else { TaxReport $dur $c } } })
$start.Add_Click({
  $mode = ($rb.Values | Where-Object { $_.Checked } | Select-Object -First 1).Tag
  if ($mode -ne 'taxconvert' -and -not (Preview $mode)) { return }
  if (Test-Path $Log) { $script:pos = (Get-Item $Log).Length } else { $script:pos = 0 }; $box.Clear()
  if ($mode -eq 'taxconvert') { $a = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSScriptRoot\SekanTaxConvert.ps1`""; if ($test.Checked) { $a += ' -Test' } } else { $a = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$PSScriptRoot\SekanRun.ps1`" -Mode $mode"; if ($test.Checked) { $a += ' -Test' }; if ($neg.Checked) { $a += ' -NegStop' } }; $script:mode = $mode
  $script:proc = Start-Process powershell.exe -ArgumentList $a -PassThru -WindowStyle Hidden
  $script:t0 = Get-Date; $script:mode = $mode; $script:userStop = $false; $hot.Start()
  $start.Enabled = $false; $stop.Enabled = $true; $st.Text = 'در حال کار…'; $f.TopMost = $false; $f.WindowState = 'Minimized'; $ban.Show() })
$doStop = {
  if ($script:proc) { $script:userStop = $true; & taskkill.exe /PID $script:proc.Id /T /F | Out-Null }
  $h = Join-Path $Folder '_hold'; if (Test-Path $h) { Get-ChildItem $h -Filter *.Foxml | ForEach-Object { Move-Item $_.FullName -Destination $Folder -Force } }
  Add-Content -Path $Log -Value ("{0:yyyy-MM-dd HH:mm:ss} Stopped by user." -f (Get-Date)) -Encoding UTF8; $ban.Hide() }
$stop.Add_Click($doStop)
# global hotkey Ctrl+Shift+Q: checked every 150 ms while a run is going (works when Sekan is in front)
$hot = New-Object Windows.Forms.Timer; $hot.Interval = 150
$hot.Add_Tick({ if (-not $script:proc) { return }
  if (([W]::GetAsyncKeyState(0x11) -band 0x8000) -and ([W]::GetAsyncKeyState(0x10) -band 0x8000) -and ([W]::GetAsyncKeyState(0x51) -band 0x8000)) { $hot.Stop(); & $doStop } })
$open.Add_Click({ if (Test-Path $Log) { Start-Process notepad.exe $Log } })
$nb = FlatBtn 'منفی‌ها' $C.gray 465 294 115 40
$nb.Add_Click({ $nl = Join-Path $Dir 'negative.log'; if (Test-Path $nl) { Start-Process notepad.exe $nl } else { [Windows.Forms.MessageBox]::Show('هنوز منفی‌ای ثبت نشده.') } })
$timer.Start(); [void]$f.ShowDialog()
