$ErrorActionPreference = 'Stop'
$manifest = Join-Path $env:LOCALAPPDATA 'Senkanthal Tools for Word/manifest.xml'
$catalog = 'HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{aef15421-cc7b-4f50-a201-02ee81a6f412}'
$previous = (Resolve-Path dist/previous.msi).Path
$current = (Resolve-Path dist/Senkanthal-Tools-Windows.msi).Path
if ((Test-Path -LiteralPath $manifest) -or (Test-Path -LiteralPath $catalog)) {
  throw 'Run installer tests in a clean Windows user profile.'
}

function Invoke-Installer([string[]] $Arguments) {
  $process = Start-Process msiexec.exe -ArgumentList ($Arguments + @('/qn', '/norestart')) -WindowStyle Hidden -Wait -PassThru
  if ($process.ExitCode -ne 0) {
    throw "Windows Installer exited with $($process.ExitCode)."
  }
}

$testShare = '\\127.0.0.1\SenkanthalToolsInstallerTest'
$expectedHash = (Get-FileHash dist/manifest.xml).Hash
$previousInstalled = $false
$currentInstalled = $false
try {
  Invoke-Installer @('/i', ('"{0}"' -f $previous), "CATALOGUNC=$testShare")
  $previousInstalled = $true
  if ((Get-ItemProperty -LiteralPath $catalog).Url -ne $testShare) {
    throw 'The requested Office catalog was not registered.'
  }
  Invoke-Installer @('/i', ('"{0}"' -f $current))
  $currentInstalled = $true
  $previousInstalled = $false
  if ((Get-ItemProperty -LiteralPath $catalog).Url -ne $testShare) {
    throw 'The catalog was lost during upgrade.'
  }
  if ((Get-FileHash -LiteralPath $manifest).Hash -ne $expectedHash) {
    throw 'The installed manifest differs from the release asset.'
  }
  Invoke-Installer @('/x', ('"{0}"' -f $current))
  $currentInstalled = $false
  if ((Test-Path -LiteralPath $manifest) -or (Test-Path -LiteralPath $catalog)) {
    throw 'Uninstall left the Office manifest or its catalog registration.'
  }
} finally {
  if ($currentInstalled) { Invoke-Installer @('/x', ('"{0}"' -f $current)) }
  if ($previousInstalled) { Invoke-Installer @('/x', ('"{0}"' -f $previous)) }
}
