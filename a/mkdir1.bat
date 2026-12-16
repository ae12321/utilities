@echo off
setlocal
set "BAT_PATH=%~f0"
powershell.exe -NoProfile -Command ^
    "$this = [IO.File]::ReadAllText($env:BAT_PATH);" ^
    "$psscript = ($this -split '(?m)^#==PowerShell_start==#', 2)[1];" ^
    "& ([scriptblock]::Create($psscript))"
exit /b %errorlevel%

#==PowerShell_start==#

$ErrorActionPreference = 'Stop'

$ScriptPath = $env:BAT_PATH # .ps1の際は、$PSScriptRoot に
$ScriptRoot = Split-Path -Parent $ScriptPath
$ScriptName = Split-Path -Leaf $ScriptPath
$ScriptBaseName = [IO.Path]::GetFileNameWithoutExtension($ScriptPath)

function main() {
    $date = Get-Date -Format 'yyyyMMdd'
    $dir = [IO.FileInfo]::new($ScriptPath).Directory
    if (!$dir.Parent) {
        throw '存在するディレクトリを取得できませんでした。'
    }
    $path = Join-Path $dir.FullName ($dir.Name + '__' + $date)
    if ([IO.Directory]::Exists($path)) {
        Write-Host "ディレクトリの作成をスキップしました。: $path"
    } else {
        [void][IO.Directory]::CreateDirectory($path)
        Write-Host "ディレクトリを作成しました。: $path"
    }
}

try {
    main
    exit 0
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}

