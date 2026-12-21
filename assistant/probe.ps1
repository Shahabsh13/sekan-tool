# Sekan Tax probe - READ ONLY. Writes SekanTaxProbe.txt on the Desktop. Changes nothing.
$ErrorActionPreference = 'Continue'
$out = Join-Path ([Environment]::GetFolderPath('Desktop')) 'SekanTaxProbe.txt'
$L = New-Object System.Collections.Generic.List[string]
function W($s) { $L.Add([string]$s) }
W "=== time $(Get-Date -Format s)  pc $env:COMPUTERNAME"
# 1) processes / windows
W "=== processes with windows"
Get-Process | Where-Object { $_.MainWindowTitle } | ForEach-Object {
  $p = ''; try { $p = $_.Path } catch {}
  W ("{0} | {1} | {2}" -f $_.ProcessName, $_.MainWindowTitle, $p) }
Write-Host 'Reading database...'
# 3) SQL tables that look like tax / invoice tables (read-only login of Sekan Bridge)
W "=== SQL"
try {
  $cf = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'SekanBridge\reader.xml'
  $cred = Import-Clixml $cf; $pw = $cred.GetNetworkCredential().Password
  $srv = 'localhost\SOKANEXPRESS'
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL','HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server\Instance Names\SQL') {
    try { $n = (Get-ItemProperty $k -ErrorAction Stop).PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | ForEach-Object { $_.Name }; if ($n -and -not ($n -contains 'SOKANEXPRESS')) { $srv = if ($n[0] -eq 'MSSQLSERVER') { 'localhost' } else { "localhost\$($n[0])" } } } catch {} }
  W "server $srv"
  function Q($db, $sql) { $cn = New-Object System.Data.SqlClient.SqlConnection "Server=$srv;Database=$db;User ID=$($cred.UserName);Password=$pw;Connect Timeout=10"; $cn.Open()
    $c = $cn.CreateCommand(); $c.CommandText = $sql; $c.CommandTimeout = 60; $r = $c.ExecuteReader(); $rows = @()
    while ($r.Read()) { $a = @(); for ($i=0; $i -lt $r.FieldCount; $i++) { $v = $r.GetValue($i); if ($v -is [byte[]]) { $v = '<bin>' }; $s = [string]$v; if ($s.Length -gt 60) { $s = $s.Substring(0,60) + '…' }; $a += ($r.GetName($i) + '=' + $s) }; $rows += ($a -join ' | ') }
    $r.Close(); $cn.Close(); return $rows }
  $dbs = Q 'master' "SELECT name AS n FROM sys.databases WHERE database_id>4 AND HAS_DBACCESS(name)=1"
  foreach ($d in $dbs) { $db = ($d -split '=',2)[1]
    W "--- db $db"
    $tabs = Q $db "SELECT t.name, (SELECT SUM(p.rows) FROM sys.partitions p WHERE p.object_id=t.object_id AND p.index_id<2) AS rws FROM sys.tables t WHERE t.name LIKE '%tax%' OR t.name LIKE '%moa%' OR t.name LIKE '%modi%' OR t.name LIKE '%sorat%' OR t.name LIKE '%Surat%' OR t.name LIKE '%invoice%' OR t.name LIKE '%Inv%' OR t.name LIKE '%status%' OR t.name LIKE '%sanad%' ORDER BY t.name"
    foreach ($t in $tabs) { W "  table: $t"
      $tn = (($t -split ' \| ')[0]).Replace('name=','')
      $cols = Q $db "SELECT c.name + ':' + ty.name FROM sys.columns c JOIN sys.types ty ON ty.user_type_id=c.user_type_id WHERE c.object_id=OBJECT_ID('$tn') ORDER BY c.column_id"
      W ("    cols: " + (($cols | ForEach-Object { ($_ -split '=',2)[1] }) -join ', '))
      try { Q $db "SELECT TOP 3 * FROM [$tn] ORDER BY 1 DESC" | ForEach-Object { W "    row: $_" } } catch { W "    (rows: $($_.Exception.Message))" } } }
} catch { W "SQL error: $($_.Exception.Message)" }
[System.IO.File]::WriteAllLines($out, $L, (New-Object System.Text.UTF8Encoding $true))
# 2) UI tree of the Sekan Tax window (in a background job, max 45 s, grids skipped)
Write-Host "Reading Sekan Tax buttons (max 90 seconds)..."
$job = Start-Job -ScriptBlock {
  Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
  $o = New-Object System.Collections.Generic.List[string]
  $root = [System.Windows.Automation.AutomationElement]::RootElement
  $wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
  $tw = [System.Windows.Automation.TreeWalker]::ControlViewWalker
  $script:n = 0
  function Dump($e, $d) {
    if ($d -gt 14 -or $script:n -gt 1500) { return }
    $script:n++
    try { $c = $e.Current; $t = $c.ControlType.ProgrammaticName.Replace('ControlType.','')
      $o.Add((' ' * ($d*2)) + "[$t] name='$($c.Name)' id='$($c.AutomationId)' class='$($c.ClassName)' rect=$($c.BoundingRectangle)") } catch { return }
    if ($t -match 'DataGrid|Table|List|Tree') { return }
    $ch = $tw.GetFirstChild($e)
    while ($ch -ne $null) { Dump $ch ($d+1); $ch = $tw.GetNextSibling($ch) }
  }
  foreach ($w in $wins) { $nm = $w.Current.Name; $o.Add("window: $nm | pid $($w.Current.ProcessId)")
    $pn = ''; try { $pn = (Get-Process -Id $w.Current.ProcessId).ProcessName } catch {}
    if ($pn -match '^(sokan|SokanTax)$') { $o.Add("=== UI tree of: $nm ($pn)"); $script:n = 0; Dump $w 0 } }
  $o
}
if (Wait-Job $job -Timeout 90) { Receive-Job $job | ForEach-Object { W $_ } } else { W "UI read timed out"; Receive-Job $job | ForEach-Object { W $_ } }
Stop-Job $job -ErrorAction SilentlyContinue; Remove-Job $job -Force -ErrorAction SilentlyContinue
[System.IO.File]::WriteAllLines($out, $L, (New-Object System.Text.UTF8Encoding $true))
Write-Host "Done: $out" -ForegroundColor Green
