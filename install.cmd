@echo off
rem Formula Formatter for Excel - installer
rem Double-click this file to run it. It runs the PowerShell script below this header,
rem for the current user only. No admin rights needed. Open it in Notepad to read it first.
setlocal
set "EFF_SELF=%~f0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = Get-Content -Raw -LiteralPath $env:EFF_SELF; $m = '#' + '#POWERSHELL' + '#' + '#'; Invoke-Expression ($s.Substring($s.IndexOf($m) + $m.Length))"
echo.
pause
exit /b
##POWERSHELL##
# Formula Formatter for Excel - installer for Excel on Windows (Microsoft 365 / Excel 2021+).
#
# Usage (PowerShell, no admin rights needed):
#   irm https://kmailmom.github.io/excel-formula-formatter/install.ps1 | iex
#
# What it does:
#   1. Downloads manifest.xml to %LOCALAPPDATA%\ExcelFormulaFormatter\manifest.xml
#   2. Registers that manifest for the current user under
#      HKCU\Software\Microsoft\Office\16.0\Wef\Developer (the same mechanism `npm start` uses)
# The add-in code itself is not installed locally; Excel loads it from https://kmailmom.github.io/excel-formula-formatter/.
# Remove it again with:  irm https://kmailmom.github.io/excel-formula-formatter/uninstall.ps1 | iex

$ErrorActionPreference = 'Stop'
$BaseUrl     = 'https://kmailmom.github.io/excel-formula-formatter/'
$AddinId     = '117076a0-2ea1-4038-be03-5425e8b2a84a'
$InstallDir  = Join-Path $env:LOCALAPPDATA 'ExcelFormulaFormatter'
$Manifest    = Join-Path $InstallDir 'manifest.xml'
$RegKey      = 'HKCU:\Software\Microsoft\Office\16.0\Wef\Developer'

Write-Host 'Formula Formatter for Excel - installer' -ForegroundColor Green

if (-not (Test-Path 'HKCU:\Software\Microsoft\Office\16.0')) {
    Write-Warning 'No Office 16.0 (Microsoft 365 / 2016+) settings found for this user. Continuing anyway.'
}

New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Invoke-WebRequest -UseBasicParsing -Uri ($BaseUrl + 'manifest.xml') -OutFile $Manifest

# Sanity check: the downloaded file must be our manifest.
[xml]$xml = Get-Content -Raw -Path $Manifest
if ($xml.OfficeApp.Id -ne $AddinId) {
    Remove-Item $Manifest -Force
    throw "Downloaded manifest has an unexpected Id ('$($xml.OfficeApp.Id)'). Aborting."
}

New-Item -Path $RegKey -Force | Out-Null
New-ItemProperty -Path $RegKey -Name $AddinId -Value $Manifest -PropertyType String -Force | Out-Null

Write-Host "Installed version $($xml.OfficeApp.Version)." -ForegroundColor Green
Write-Host ''
if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
    Write-Host '1. Excel is running: close ALL Excel windows, then start Excel again.' -ForegroundColor Yellow
} else {
    Write-Host '1. Start Excel.'
}
Write-Host '2. Go to Home > Add-ins and choose "Formula Formatter for Excel" under Developer Add-ins.'
Write-Host '3. The "Formula Formatter" tab then appears on the ribbon.'

