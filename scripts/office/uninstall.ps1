[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Join-Path $env:LOCALAPPDATA 'Senkanthal\Office'; $manifest = Join-Path $root 'manifest.xml'; $state = Join-Path $root 'install.json'
$reg = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'; $id = '3cbbf743-a810-4706-8cdb-52356548a384'
$installed = Test-Path -LiteralPath $manifest
$registered = $false
if (Test-Path -LiteralPath $reg) { $registered = [bool](Get-ItemProperty -LiteralPath $reg -Name $id -ErrorAction SilentlyContinue) }
if (-not $installed -and -not $registered) { Write-Host 'Senkanthal Office is already uninstalled.'; exit 0 }
Write-Host 'Senkanthal Office installation detected.'
if ($registered) { Write-Host "- Production registration: $id" }
if ($installed) { Write-Host "- Manifest: $manifest" }
if ((Read-Host 'Remove this Senkanthal Office installation? (Y/N)') -notmatch '^(?i)y(es)?$') { Write-Host 'Uninstall cancelled.'; exit 0 }
if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) { throw 'Microsoft Word is running. Close Word and run uninstall again. Word was not terminated.' }
if (Test-Path -LiteralPath $reg) { $entry = Get-ItemProperty -LiteralPath $reg -Name $id -ErrorAction SilentlyContinue; if ($entry -and $entry.PSObject.Properties[$id].Value -eq $manifest) { Remove-ItemProperty -LiteralPath $reg -Name $id -Force -ErrorAction SilentlyContinue } }
Remove-Item -LiteralPath $manifest -Force -ErrorAction SilentlyContinue; Remove-Item -LiteralPath $state -Force -ErrorAction SilentlyContinue
if ((Test-Path -LiteralPath $root -PathType Container) -and -not (Get-ChildItem -LiteralPath $root -Force | Select-Object -First 1)) { Remove-Item -LiteralPath $root -Force -ErrorAction SilentlyContinue }
Write-Host 'Senkanthal Office was removed for the current user. Other Office add-ins and the development installation were preserved.'
