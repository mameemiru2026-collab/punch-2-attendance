$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

py -m pip install -r (Join-Path $root "desktop-requirements.txt")
if ($LASTEXITCODE -ne 0) {
    throw "Could not install desktop build requirements."
}

$arguments = @(
    "-m", "PyInstaller",
    "--clean",
    "--noconfirm",
    "--onefile",
    "--windowed",
    "--name", "AttendancePayroll",
    "--distpath", (Join-Path $root "dist"),
    "--workpath", (Join-Path $root "build\work"),
    "--specpath", (Join-Path $root "build\spec"),
    "--add-data", ((Join-Path $root "static") + ";static"),
    "--add-data", ((Join-Path $root "attendance.db") + ";."),
    "--collect-all", "webview",
    "--collect-all", "uvicorn",
    "--hidden-import", "webview.platforms.edgechromium",
    (Join-Path $root "desktop_app.py")
)

py @arguments
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller could not build the desktop executable."
}

Write-Output ("Built: " + (Join-Path $root "dist\AttendancePayroll.exe"))
