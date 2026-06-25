# Dev-only: render a clean synthetic income statement to a PNG with KNOWN ground
# truth, so we can score extract.ps1 accuracy precisely. Not shipped in the add-in.
param([string]$Out = (Join-Path $PSScriptRoot "..\test\sample-is.png"))
Add-Type -AssemblyName System.Drawing
$dir = Split-Path $Out; if(-not (Test-Path $dir)){ New-Item -ItemType Directory -Force -Path $dir | Out-Null }

$W = 760; $H = 470
$bmp = New-Object System.Drawing.Bitmap $W,$H
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::White)
$g.TextRenderingHint = 'ClearTypeGridFit'

$fT  = New-Object System.Drawing.Font('Calibri',13,[System.Drawing.FontStyle]::Bold)
$fU  = New-Object System.Drawing.Font('Calibri',9,[System.Drawing.FontStyle]::Italic)
$fH  = New-Object System.Drawing.Font('Calibri',10,[System.Drawing.FontStyle]::Bold)
$f   = New-Object System.Drawing.Font('Calibri',10,[System.Drawing.FontStyle]::Regular)
$fB  = New-Object System.Drawing.Font('Calibri',10,[System.Drawing.FontStyle]::Bold)
$blk = [System.Drawing.Brushes]::Black
$pen = New-Object System.Drawing.Pen([System.Drawing.Color]::Black,1)

$g.DrawString('Acme Corp - Consolidated Statements of Operations', $fT, $blk, 20, 14)
$g.DrawString('($ in millions, except per share data)', $fU, $blk, 20, 38)

# column x positions (right-aligned numbers)
$cx = @(560, 650, 740)
$hdr = @('2023','2022','2021')
$y = 70
$sf = New-Object System.Drawing.StringFormat; $sf.Alignment = 'Far'
for($i=0;$i -lt 3;$i++){ $g.DrawString($hdr[$i], $fH, $blk, $cx[$i], $y, $sf) }
$g.DrawLine($pen, 20, $y+20, 740, $y+20)

# rows: label, indent(px), bold, values
$rows = @(
  @('Revenue',           20, $false, @('12,450','11,200','9,980')),
  @('Cost of revenue',   20, $false, @('(7,470)','(6,830)','(6,140)')),
  @('Gross profit',      20, $true,  @('4,980','4,370','3,840')),
  @('Research and development', 40, $false, @('(1,210)','(1,050)','(   920)')),
  @('Sales and marketing',      40, $false, @('(1,640)','(1,520)','(1,410)')),
  @('General and administrative',40,$false, @('(  680)','(  610)','(  560)')),
  @('Operating income',  20, $true,  @('1,450','1,190','950')),
  @('Interest expense',  20, $false, @('(  120)','(  135)','(  150)')),
  @('Income before taxes',20,$true,  @('1,330','1,055','800')),
  @('Provision for income taxes',20,$false,@('(  293)','(  232)','(  176)')),
  @('Net income',        20, $true,  @('1,037','823','624')),
  @('Diluted EPS',       20, $false, @('3.42','2.71','2.05')),
  @('Operating margin',  20, $false, @('11.6%','10.6%','9.5%'))
)
$y = 100
foreach($r in $rows){
  $lblFont = if($r[2]){ $fB } else { $f }
  $g.DrawString($r[0], $lblFont, $blk, (20 + $r[1]), $y)
  $vals = $r[3]
  for($i=0;$i -lt 3;$i++){ $g.DrawString($vals[$i], $(if($r[2]){$fB}else{$f}), $blk, $cx[$i], $y, $sf) }
  if($r[2]){ $g.DrawLine($pen, 360, $y-2, 740, $y-2) }
  $y += 26
}
$g.Dispose()
$bmp.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
Write-Host "Wrote $Out"
