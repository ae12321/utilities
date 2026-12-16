@echo off
setlocal
set "MKDIR_SCRIPT=%~f0"
powershell.exe -NoProfile -Command "$src = [IO.File]::ReadAllText($env:MKDIR_SCRIPT); & ([scriptblock]::Create(($src -split '(?m)^#==PowerShell_start==#', 2)[1]))"
exit /b %errorlevel%

#==PowerShell_start==#

$ErrorActionPreference = 'Stop'
try {
    $date = Get-Date -Format 'yyyyMMdd'
    $dir = [IO.FileInfo]::new($env:MKDIR_SCRIPT).Directory
    if (!$dir.Parent) {
        throw 'Place mkdir.bat in a non-root directory.'
    }
    $path = Join-Path $dir.FullName ($dir.Name + '__' + $date)
    if ([IO.Directory]::Exists($path)) {
        Write-Host "Skipped: $path"
    } else {
        [void][IO.Directory]::CreateDirectory($path)
        Write-Host "Created: $path"
    }
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}

