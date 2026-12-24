# Creates a "Stockist Report" shortcut on the desktop that opens the app window.
$proj = $PSScriptRoot
$pythonw = Join-Path $proj ".venv\Scripts\pythonw.exe"
if (-not (Test-Path $pythonw)) {
    Write-Error "Run 'uv sync' in $proj first."
    exit 1
}
$desktop = [Environment]::GetFolderPath("Desktop")
$shell = New-Object -ComObject WScript.Shell
$link = $shell.CreateShortcut((Join-Path $desktop "Stockist Report.lnk"))
$link.TargetPath = $pythonw
$link.Arguments = '"' + (Join-Path $proj "app.py") + '"'
$link.WorkingDirectory = $proj
$link.Description = "Stockist Report Automation"
$link.Save()
Write-Output "Shortcut created: $(Join-Path $desktop 'Stockist Report.lnk')"
