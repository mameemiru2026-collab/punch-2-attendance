$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

py -m pip install -r (Join-Path $root "desktop-requirements.txt")
if ($LASTEXITCODE -ne 0) {
    throw "Could not install desktop build requirements."
}

$seedPath = Join-Path $root "build\desktop-seed\attendance.db"
py -c "from desktop_app import create_color_seed_database; from pathlib import Path; create_color_seed_database(Path(r'$root\attendance.db'), Path(r'$seedPath'))"
if ($LASTEXITCODE -ne 0) {
    throw "Could not prepare an empty desktop database with saved color settings."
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
    "--add-data", ($seedPath + ";."),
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
