[CmdletBinding()]
param([string]$Channel = $env:SENKANTHAL_OFFICE_CHANNEL, [string]$Version = $env:SENKANTHAL_OFFICE_VERSION)
$ErrorActionPreference = 'Stop'
$installer = Join-Path ([IO.Path]::GetTempPath()) ('senkanthal-office-install-' + [Guid]::NewGuid() + '.ps1')
try { Invoke-WebRequest -Uri 'https://dist.senkanthal.org/office/install.ps1' -OutFile $installer -UseBasicParsing -MaximumRedirection 3; & $installer -Channel $Channel -Version $Version } finally { Remove-Item -LiteralPath $installer -Force -ErrorAction SilentlyContinue }
