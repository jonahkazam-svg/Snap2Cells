# Snap2Cells installer / builder.
# Compiles addin\mSnap.bas + a generated engine module + addin\customUI14.xml into
# a registered Excel ribbon add-in (.xlam). The vision engine (tools\extract.ps1) is
# EMBEDDED into the add-in, which writes it to %TEMP% at runtime - so the installed
# add-in is fully self-contained.
#
# NOTE: on Click-to-Run O365 the VBA object model is NOT exposed to Excel instances
# created via COM "-Embedding" (New-Object). So to import the VBA we launch EXCEL.EXE
# normally and attach via its window handle (AccessibleObjectFromWindow). All Excel
# windows must be CLOSED while this runs.
$ErrorActionPreference = "Stop"
$root    = Split-Path -Parent $MyInvocation.MyCommand.Path
$basPath = Join-Path $root "addin\mSnap.bas"
$cuiPath = Join-Path $root "addin\customUI14.xml"
$srcPs   = Join-Path $root "tools\extract.ps1"
$appDir  = Join-Path $env:APPDATA "Snap2Cells"
$toolsDir= Join-Path $appDir "tools"
$addinPath = Join-Path $env:APPDATA "Microsoft\AddIns\Snap2Cells.xlam"
$enc = New-Object System.Text.UTF8Encoding($false)

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class XlAcc {
  [DllImport("user32.dll", SetLastError=true)]
  public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr child, string cls, string title);
  [DllImport("oleacc.dll")]
  public static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] ref object ppvObject);
}
"@

function Step($m){ Write-Host "==> $m" -ForegroundColor Cyan }
# grab the Application object of a launched Excel directly from its window handle
# (avoids the flaky Running-Object-Table / GetActiveObject path)
function Get-ExcelByWindow {
  $hXL = [XlAcc]::FindWindowEx([IntPtr]::Zero,[IntPtr]::Zero,"XLMAIN",$null)
  if($hXL -eq [IntPtr]::Zero){ return $null }
  $hDesk = [XlAcc]::FindWindowEx($hXL,[IntPtr]::Zero,"XLDESK",$null)
  if($hDesk -eq [IntPtr]::Zero){ return $null }
  $hE7 = [XlAcc]::FindWindowEx($hDesk,[IntPtr]::Zero,"EXCEL7",$null)
  if($hE7 -eq [IntPtr]::Zero){ return $null }
  $iid = [Guid]"00020400-0000-0000-C000-000000000046"  # IID_IDispatch
  $obj = $null
  $hr = [XlAcc]::AccessibleObjectFromWindow($hE7, 0xFFFFFFF0, [ref]$iid, [ref]$obj)  # OBJID_NATIVEOM
  if($hr -ne 0 -or $obj -eq $null){ return $null }
  try { return $obj.Application } catch { return $null }
}
function Release($o){ try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {} }
function Invoke-Retry($block, $tries=25){
  for($i=0; $i -lt $tries; $i++){
    try { return (& $block) } catch { if($i -eq $tries-1){ throw }; Start-Sleep -Milliseconds 500 }
  }
}
function KillLeaked { Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { [string]::IsNullOrEmpty($_.MainWindowTitle) } | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} } }
function KillAllExcel { Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} }; Start-Sleep -Milliseconds 400 }

function Resolve-ExcelExe {
  $c = (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\Excel.Application\CLSID").'(default)'
  $s = (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\CLSID\$c\LocalServer32").'(default)'
  return ($s -replace '/automation','').Trim().Trim('"')
}
# turn extract.ps1 into a VBA module that returns it as a string (BrainSource),
# so the add-in writes the engine to disk itself at runtime (real write, no install)
function Generate-Brain($psFile, $outBas){
  $lines = Get-Content $psFile
  $sb = New-Object System.Text.StringBuilder
  [void]$sb.AppendLine('Attribute VB_Name = "mBrain"')
  [void]$sb.AppendLine('Option Explicit')
  [void]$sb.AppendLine('Public Function BrainSource() As String')
  [void]$sb.AppendLine('Dim s As String')
  $max = 200
  foreach($ln in $lines){
    $raw = ($ln -replace "`t","  ")
    if($raw.Length -eq 0){ [void]$sb.AppendLine('s = s & vbCrLf'); continue }
    for($i=0; $i -lt $raw.Length; $i += $max){
      $chunk = $raw.Substring($i, [Math]::Min($max, $raw.Length - $i))
      $chunk = $chunk -replace '"','""'
      $tail = if(($i + $max) -ge $raw.Length){ ' & vbCrLf' } else { '' }
      [void]$sb.AppendLine('s = s & "' + $chunk + '"' + $tail)
    }
  }
  [void]$sb.AppendLine('BrainSource = s')
  [void]$sb.AppendLine('End Function')
  [IO.File]::WriteAllText($outBas, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}
function New-ExcelEmbed {
  $x = New-Object -ComObject Excel.Application
  $x.Visible = $false; $x.DisplayAlerts = $false
  try { $x.AutomationSecurity = 1 } catch {}
  return $x
}
# normally-launched Excel (VBA object model available) with a blank workbook open.
# Uses a NON-temp file location (temp triggers Protected View, which blocks ROT
# registration and the attach). Self-retries launch+attach.
function Start-ExcelNormal {
  $dir = Join-Path $env:USERPROFILE "Documents"
  if(-not (Test-Path $dir)){ $dir = $env:USERPROFILE }
  $blank = Join-Path $dir "snap_blank.xlsx"
  if(-not (Test-Path $blank)){
    $e = New-ExcelEmbed; $b = $e.Workbooks.Add(); $b.SaveAs($blank,51); $b.Close($false); $e.Quit()
    Release $b; Release $e; [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 400; KillLeaked
  }
  $exe = Resolve-ExcelExe
  for($try=1; $try -le 3; $try++){
    KillLeaked
    Start-Process -FilePath $exe -ArgumentList ('"' + $blank + '"') | Out-Null
    $x = $null
    for($i=0; $i -lt 45 -and $x -eq $null; $i++){
      Start-Sleep -Seconds 1
      $x = Get-ExcelByWindow
      if($x -eq $null){ try { $x = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application") } catch {} }
    }
    if($x -ne $null){
      for($i=0; $i -lt 40; $i++){ try { $null = $x.Version; break } catch { Start-Sleep -Milliseconds 500 } }
      try { $x.DisplayAlerts = $false } catch {}
      try { $x.Visible = $false } catch {}
      return $x
    }
    Write-Host "  attach failed - relaunching ($try)"
    KillAllExcel; Start-Sleep -Seconds 1
  }
  throw "Could not attach to a normally-launched Excel after retries."
}

# ---- preflight ----
$openExcel = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { -not [string]::IsNullOrEmpty($_.MainWindowTitle) }
if($openExcel){
  Write-Host "Excel is open: '$($openExcel[0].MainWindowTitle)'. Save & close all Excel windows, then re-run." -ForegroundColor Yellow
  exit 2
}
KillAllExcel

# ---- 0. version + trust ----
$ver = "16.0"
try { $cv=(Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\Excel.Application\CurVer").'(default)'; if($cv -match '\.(\d+)$'){ $ver=$Matches[1]+".0" } } catch {}
Step "Excel $ver - enabling VBA project trust"
$sec = "HKCU:\Software\Microsoft\Office\$ver\Excel\Security"
if(-not (Test-Path $sec)){ New-Item -Path $sec -Force | Out-Null }
New-ItemProperty -Path $sec -Name AccessVBOM -Value 1 -PropertyType DWord -Force | Out-Null

# (The vision engine is embedded into the add-in and written to %TEMP% at runtime,
#  so there is no separate brain file or API key to stage here. The user sets their
#  key once via the add-in's 'API Key' button -> %APPDATA%\Snap2Cells\key.txt.)

# ---- 2. uninstall any prior copy, remove file ----
Step "Removing previous add-in (if any)"
try { $x = New-ExcelEmbed; foreach($a in $x.AddIns){ if($a.Name -ieq "Snap2Cells.xlam"){ try { $a.Installed=$false } catch {} } }; $x.Quit(); Release $x } catch {}
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 400; KillLeaked
if(Test-Path $addinPath){ Remove-Item $addinPath -Force }

# ---- 3. compile the .xlam (normal launch so VBProject is reachable) ----
$mBrain = Join-Path $root "addin\mBrain.bas"
Generate-Brain $srcPs $mBrain
$built = $false
for($attempt=1; $attempt -le 4 -and -not $built; $attempt++){
  Step "Compiling add-in (attempt $attempt)"
  $x = $null
  try {
    $x = Start-ExcelNormal
    $wb = Invoke-Retry { $x.Workbooks.Add() }
    $vp = $null; for($i=0; $i -lt 30 -and $vp -eq $null; $i++){ try { $vp = $wb.VBProject } catch {}; if($vp -eq $null){ Start-Sleep -Milliseconds 500 } }
    if($vp -eq $null){ throw "VBProject not ready" }
    Invoke-Retry { $vp.VBComponents.Import($basPath) } | Out-Null
    Invoke-Retry { $vp.VBComponents.Import($mBrain) } | Out-Null
    Invoke-Retry { $wb.SaveAs($addinPath, 55) } | Out-Null   # 55 = xlOpenXMLAddIn (.xlam)
    try { $wb.Close($false) } catch {}; Release $wb
    $x.Quit(); Release $x
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 700; KillAllExcel
    $built = (Test-Path $addinPath)
  } catch {
    Write-Host ("  attempt $attempt failed: " + $_.Exception.Message)
    if($x -ne $null){ try { $x.Quit() } catch {}; Release $x }
    KillAllExcel; Start-Sleep -Seconds 1
  }
}
if(-not $built){ throw "Add-in file was not created after retries." }

# ---- 4. inject ribbon UI into the package ----
Step "Injecting ribbon UI"
Add-Type -AssemblyName System.IO.Compression | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null
$cui = [IO.File]::ReadAllText($cuiPath)
$zip = [System.IO.Compression.ZipFile]::Open($addinPath, 'Update')
try {
  $old = $zip.GetEntry('customUI/customUI14.xml'); if($old){ $old.Delete() }
  $e = $zip.CreateEntry('customUI/customUI14.xml')
  $sw = New-Object System.IO.StreamWriter($e.Open(), $enc); $sw.Write($cui); $sw.Dispose()
  $rel = $zip.GetEntry('_rels/.rels')
  $srdr = New-Object System.IO.StreamReader($rel.Open()); $relXml = $srdr.ReadToEnd(); $srdr.Dispose()
  if($relXml -notmatch 'ui/extensibility'){
    $addrel = '<Relationship Id="rIdSnapUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
    $relXml = $relXml -replace '</Relationships>', ($addrel + '</Relationships>')
    $rel.Delete()
    $e2 = $zip.CreateEntry('_rels/.rels')
    $sw2 = New-Object System.IO.StreamWriter($e2.Open(), $enc); $sw2.Write($relXml); $sw2.Dispose()
  }
} finally { $zip.Dispose() }

# ---- 5. register + install ----
Step "Registering add-in"
$x = New-ExcelEmbed
$wb2 = $x.Workbooks.Add()
$ai = $null
foreach($a in $x.AddIns){ if($a.Name -ieq "Snap2Cells.xlam"){ $ai = $a } }
if(-not $ai){ $ai = $x.AddIns.Add($addinPath) }
$ai.Installed = $true
$wb2.Close($false); Release $wb2
$x.Quit(); Release $x
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); Start-Sleep -Milliseconds 700; KillLeaked

Step "DONE"
Write-Host ""
Write-Host "Add-in : $addinPath  (exists: $(Test-Path $addinPath))"
Write-Host ""
Write-Host "Open Excel -> 'Snap2Cells' tab. First time: click 'API Key' and paste your OpenAI key."
Write-Host "Then paste a screenshot of a financial table, select it, and click 'Picture to Table'."
