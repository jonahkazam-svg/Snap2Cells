# Snap2Cells - one-line installer
#   irm https://raw.githubusercontent.com/jonahkazam-svg/Snap2Cells/main/install.ps1 | iex
$ErrorActionPreference = 'Stop'
$repo   = 'jonahkazam-svg/Snap2Cells'
$branch = 'main'

Write-Host ""
Write-Host "  Snap2Cells installer" -ForegroundColor Cyan
Write-Host "  --------------------"

# Excel must be closed - the build drives Excel's VBA editor
$open = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { -not [string]::IsNullOrEmpty($_.MainWindowTitle) }
if($open){
  Write-Host "  Please close ALL Excel windows first, then run this again." -ForegroundColor Yellow
  return
}

# download the repo
$dest = Join-Path $env:TEMP ("Snap2Cells_" + [Guid]::NewGuid().ToString('N').Substring(0,8))
$zip  = "$dest.zip"
Write-Host "  Downloading..."
Invoke-WebRequest "https://github.com/$repo/archive/refs/heads/$branch.zip" -OutFile $zip -UseBasicParsing
Expand-Archive $zip $dest -Force
$src = Join-Path $dest "Snap2Cells-$branch"

# build + register the add-in
Write-Host "  Building the add-in (Excel may flash open and closed - that's normal)..."
& (Join-Path $src "build-addin.ps1")

Write-Host ""
Write-Host "  Installed. Open Excel -> 'Snap2Cells' tab:" -ForegroundColor Green
Write-Host "    1. Click 'API Key' once and paste your OpenAI key." -ForegroundColor Green
Write-Host "    2. Paste a screenshot of a financial table, select it, click 'Picture to Table'." -ForegroundColor Green
