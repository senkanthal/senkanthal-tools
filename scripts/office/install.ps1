[CmdletBinding()]
param(
  [ValidateSet('stable', 'beta', 'prerelease', 'latest')]
  [string]$Channel = $env:SENKANTHAL_OFFICE_CHANNEL,
  [string]$Version = $env:SENKANTHAL_OFFICE_VERSION
)

$ErrorActionPreference = 'Stop'
$BaseUrl = 'https://dist.senkanthal.org/office'
$ProductionId = '3cbbf743-a810-4706-8cdb-52356548a384'
$InstallRoot = Join-Path $env:LOCALAPPDATA 'Senkanthal\Office'
$ManifestPath = Join-Path $InstallRoot 'manifest.xml'
$StatePath = Join-Path $InstallRoot 'install.json'
$RegistryPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'

function Fail([string]$Message) { throw $Message }
function Get-SecureText([string]$Url, [string]$Destination) {
  if (-not $Url.StartsWith('https://dist.senkanthal.org/', [StringComparison]::OrdinalIgnoreCase)) { Fail 'Refusing a download outside the Senkanthal distribution origin.' }
  try { Invoke-WebRequest -Uri $Url -OutFile $Destination -UseBasicParsing -MaximumRedirection 3 } catch { Fail "Download failed: $Url ($($_.Exception.Message))" }
  if (-not (Test-Path -LiteralPath $Destination)) { Fail "Download returned no file: $Url" }
}
function Get-ChannelVersion([string]$Name, [string]$Temp) {
  try {
    $file = Join-Path $Temp "$Name-release.json"
    Get-SecureText "$BaseUrl/$Name/release.json" $file
    $metadata = Get-Content -Raw -LiteralPath $file | ConvertFrom-Json
    if ($metadata.product -ne 'office' -or $metadata.version -notmatch '^v[0-9]+\.[0-9]+\.[0-9]+(?:-(?:beta|rc)\.[0-9]+)?$') { return $null }
    if ($Name -eq 'stable' -and $metadata.version -match '-') { return $null }
    return $metadata.version
  } catch { return $null }
}
function Select-Channel([string]$Temp) {
  Write-Host 'Available Senkanthal Office channels:'
  $names = @('stable', 'beta', 'prerelease')
  $available = @{}
  for ($index = 0; $index -lt $names.Count; $index++) {
    $version = Get-ChannelVersion $names[$index] $Temp
    $available[[string]($index + 1)] = $names[$index]
    Write-Host ("[{0}] {1}: {2}" -f ($index + 1), $names[$index], $(if ($version) { $version } else { 'unavailable' }))
  }
  while ($true) {
    $choice = Read-Host 'Select a channel (1-3, or name)'
    if ([string]::IsNullOrWhiteSpace($choice)) {
      if ($available['1'] -and (Get-ChannelVersion 'stable' $Temp)) { return 'stable' }
      Write-Host 'Stable/latest is unavailable. Select another published channel.'
      continue
    }
    if ($available.ContainsKey($choice)) { return $available[$choice] }
    if ($names -contains $choice) { return $choice }
    Write-Host 'Choose an available channel by number or name.'
  }
}
function Get-Release([string]$Temp) {
  if ($Version) {
    if ($Version -notmatch '^v[0-9]+\.[0-9]+\.[0-9]+(?:-(?:beta|rc)\.[0-9]+)?$') { Fail 'Version must be a published SemVer tag.' }
    $url = "$BaseUrl/versions/$Version/release.json"
  } else {
    $selected = if ($Channel -eq 'latest') { 'stable' } else { $Channel }
    $url = "$BaseUrl/$selected/release.json"
  }
  $file = Join-Path $Temp 'release.json'; Get-SecureText $url $file
  try { $release = Get-Content -Raw -LiteralPath $file | ConvertFrom-Json } catch { Fail 'Release metadata is not valid JSON.' }
  if ($release.schemaVersion -ne 1 -or $release.product -ne 'office' -or $release.version -notmatch '^v[0-9]+\.[0-9]+\.[0-9]+(?:-(?:beta|rc)\.[0-9]+)?$') { Fail 'Release metadata is invalid or incomplete.' }
  if ($Version -and $release.version -ne $Version) { Fail 'Requested version does not match release metadata.' }
  if (-not $Version -and $Channel -eq 'stable' -and $release.version -match '-') { Fail 'No stable release is available for the stable channel.' }
  return $release
}
function Test-Manifest([string]$Path, [string]$ExpectedBase) {
  $raw = Get-Content -Raw -LiteralPath $Path
  if ($raw -match '<!DOCTYPE|<!ENTITY|SYSTEM\s+["'']|PUBLIC\s+["'']') { Fail 'Manifest contains prohibited external XML declarations.' }
  $settings = New-Object System.Xml.XmlReaderSettings; $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit; $settings.XmlResolver = $null
  $reader = [System.Xml.XmlReader]::Create($Path, $settings)
  try { while ($reader.Read()) {} } catch { Fail "Manifest is not well-formed XML: $($_.Exception.Message)" } finally { $reader.Dispose() }
  $xml = New-Object System.Xml.XmlDocument; $xml.XmlResolver = $null; $xml.Load($Path)
  $id = $xml.SelectSingleNode('//*[local-name()="Id"]')
  if (-not $id -or $id.InnerText -ne $ProductionId) { Fail 'Manifest does not contain the expected production add-in identity.' }
  foreach ($attribute in $xml.SelectNodes('//@*')) { if ($attribute.Value -match '^https?://' -and -not $attribute.Value.StartsWith($ExpectedBase, [StringComparison]::OrdinalIgnoreCase)) { Fail "Manifest contains an unexpected resource origin: $($attribute.Value)" } }
}
function Test-Checksum([string]$Sums, [string]$File) {
  $line = Get-Content -LiteralPath $Sums | Where-Object { $_ -match '\s+manifest\.xml$' } | Select-Object -First 1
  if (-not $line -or $line -notmatch '^([0-9a-fA-F]{64})\s+\*?manifest\.xml$') { Fail 'SHA256SUMS has no manifest.xml entry.' }
  $actual = (Get-FileHash -LiteralPath $File -Algorithm SHA256).Hash.ToLowerInvariant()
  if ($actual -ne $Matches[1].ToLowerInvariant()) { Fail 'Manifest checksum verification failed.' }
}

if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) { Fail 'Microsoft Word is running. Close Word and run the installer again. Word was not terminated.' }
$temp = Join-Path ([IO.Path]::GetTempPath()) ('senkanthal-office-' + [Guid]::NewGuid()); New-Item -ItemType Directory -Path $temp | Out-Null
try {
  Write-Host 'Senkanthal Office Installer'; Write-Host 'Platform: Windows'
  if (-not $Version -and -not $Channel) { $Channel = Select-Channel $temp }
  if (-not $Version -and -not $Channel) { $Channel = 'stable' }
  $release = Get-Release $temp; $base = "$BaseUrl/versions/$($release.version)"
  $manifest = Join-Path $temp 'manifest.xml'; $sums = Join-Path $temp 'SHA256SUMS'
  Get-SecureText "$base/manifest.xml" $manifest; Get-SecureText "$base/SHA256SUMS" $sums
  Test-Checksum $sums $manifest; Test-Manifest $manifest $base
  New-Item -ItemType Directory -Force -Path $InstallRoot | Out-Null
  $staged = Join-Path $InstallRoot 'manifest.xml.new'; $backup = Join-Path $temp 'manifest.previous'; $hadPrevious = Test-Path -LiteralPath $ManifestPath
  if ($hadPrevious) { Copy-Item -LiteralPath $ManifestPath -Destination $backup }
  try {
    Copy-Item -LiteralPath $manifest -Destination $staged -Force; Move-Item -LiteralPath $staged -Destination $ManifestPath -Force
    New-Item -Path $RegistryPath -Force | Out-Null
    New-ItemProperty -Path $RegistryPath -Name $ProductionId -Value $ManifestPath -PropertyType String -Force | Out-Null
    [ordered]@{ schemaVersion = 1; product = 'office'; version = $release.version; channel = if ($Version) { $null } else { if ($Channel -eq 'latest') { 'stable' } else { $Channel } }; manifest = $ManifestPath } | ConvertTo-Json | Set-Content -LiteralPath $StatePath -Encoding UTF8
  } catch {
    if ($hadPrevious) { Copy-Item -LiteralPath $backup -Destination $ManifestPath -Force } else { Remove-Item -LiteralPath $ManifestPath -Force -ErrorAction SilentlyContinue }
    throw
  }
  Write-Host "[OK] Release resolved: $($release.version)"; Write-Host '[OK] Manifest downloaded and integrity verified'; Write-Host '[OK] Production add-in registered for the current user'; Write-Host 'Installation completed successfully. Restart Microsoft Word to access Senkanthal.'
} finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
