# Setup script — downloads SheetJS locally and launches the viewer
# Run once: powershell -ExecutionPolicy Bypass -File setup.ps1

$jsDir  = Join-Path $PSScriptRoot "js"
$target = Join-Path $jsDir "xlsx.full.min.js"

if (Test-Path $target) {
    Write-Host "[OK] SheetJS already present at $target" -ForegroundColor Green
} else {
    Write-Host "Downloading SheetJS (xlsx.full.min.js)..." -ForegroundColor Cyan
    $url = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"
    try {
        Invoke-WebRequest -Uri $url -OutFile $target -UseBasicParsing
        Write-Host "[OK] Downloaded SheetJS successfully." -ForegroundColor Green
    } catch {
        Write-Host "[ERROR] Download failed: $_" -ForegroundColor Red
        Write-Host "Manual fallback: visit https://sheetjs.com and download xlsx.full.min.js into the js\ folder." -ForegroundColor Yellow
        exit 1
    }
}

Write-Host ""
Write-Host "Launching Excel Viewer on http://localhost:8080 ..." -ForegroundColor Cyan
python server.py
