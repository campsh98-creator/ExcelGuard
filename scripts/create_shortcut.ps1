param(
    [string]$ShortcutPath = (Join-Path ([Environment]::GetFolderPath("DesktopDirectory")) "ExcelGuard.lnk"),
    [switch]$Classic
)

$ErrorActionPreference = "Stop"
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$PythonW = Join-Path $RepoRoot ".venv\Scripts\pythonw.exe"
$Launcher = Join-Path $RepoRoot "scripts\launch_gui.pyw"

if (-not (Test-Path $PythonW)) {
    throw "pythonw.exe non trovato in $PythonW"
}
if (-not (Test-Path $Launcher)) {
    throw "Launcher non trovato in $Launcher"
}

$Flag = if ($Classic) { "--classic" } else { "--modern" }
$Desc = if ($Classic) {
    "ExcelGuard v0.7.0 (Fallback Classico) - Assistente AI Excel e validazione"
} else {
    "ExcelGuard v0.7.0 - AI Spreadsheet Studio, riparazione e validazione"
}

$Shell = New-Object -ComObject WScript.Shell
$Shortcut = $Shell.CreateShortcut($ShortcutPath)
$Shortcut.TargetPath = $PythonW
$Shortcut.Arguments = "`"$Launcher`" $Flag"
$Shortcut.WorkingDirectory = $RepoRoot
$Shortcut.Description = $Desc
$Shortcut.Save()

Write-Output "SHORTCUT_CREATED=$ShortcutPath"
Write-Output "TARGET=$($Shortcut.TargetPath)"
Write-Output "ARGUMENTS=$($Shortcut.Arguments)"
Write-Output "WORKDIR=$($Shortcut.WorkingDirectory)"
Write-Output "DESCRIPTION=$($Shortcut.Description)"
