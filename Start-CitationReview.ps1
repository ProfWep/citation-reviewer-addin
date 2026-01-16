# Citation Review Add-in Launcher
# Run this to start the server and open the add-in in Word

# Start Python server in background
$serverPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$pythonExe = "python"

# Check if Python is available
try {
    $null = & $pythonExe --version 2>&1
} catch {
    Write-Host "❌ Python not found. Please install Python from https://python.org"
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "🚀 Starting Citation Review Server..."
$process = Start-Process $pythonExe -ArgumentList "$serverPath\serve-local.py" -PassThru

Start-Sleep -Seconds 2

Write-Host "✅ Server started on http://localhost:8080"
Write-Host ""
Write-Host "📖 To use the add-in in Word:"
Write-Host "1. Open Word"
Write-Host "2. File → Options → Trust Center → Trust Center Settings"
Write-Host "3. Click 'Trusted Add-in Catalogs'"
Write-Host "4. Add Catalog URL: http://localhost:8080/"
Write-Host "5. Insert → Get Add-ins → My Add-ins → My Organization"
Write-Host ""
Write-Host "💡 Keep this window open while using the add-in"
Write-Host "⚠️  Close this window to stop the server"
Write-Host ""
Read-Host "Press Enter to continue running server..."

# Keep server running until user stops it
Wait-Process -Id $process.Id
