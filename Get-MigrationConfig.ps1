[CmdletBinding()]
param(
    [string]$LocalConfigPath = (Join-Path (Join-Path $PSScriptRoot 'vars') 'MigrationConfig.local.json')
)

$ErrorActionPreference = 'Stop'

function Read-SettingsObject([string]$Path) {
    $data = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($Path))
    if ($data -isnot [pscustomobject]) { throw "Configuration must be a JSON object: $Path" }
    return $data
}

$defaults = Read-SettingsObject (Join-Path (Join-Path $PSScriptRoot 'vars') 'MigrationConfig.json')
$settings = @{}
foreach ($property in $defaults.PSObject.Properties) {
    $settings[$property.Name] = $property.Value
}

# Existing installations may still have an ignored root-level override.
# Prefer vars/ and use the legacy location only when no new override exists.
if (-not $PSBoundParameters.ContainsKey('LocalConfigPath') -and -not (Test-Path -LiteralPath $LocalConfigPath -PathType Leaf)) {
    $legacyLocalConfigPath = Join-Path $PSScriptRoot 'MigrationConfig.local.json'
    if (Test-Path -LiteralPath $legacyLocalConfigPath -PathType Leaf) { $LocalConfigPath = $legacyLocalConfigPath }
}

if (Test-Path -LiteralPath $LocalConfigPath -PathType Leaf) {
    $overrides = Read-SettingsObject $LocalConfigPath
    foreach ($property in $overrides.PSObject.Properties) {
        if (-not $settings.ContainsKey($property.Name)) {
            throw "Unknown migration configuration setting: $($property.Name)"
        }
        $settings[$property.Name] = $property.Value
    }
}

foreach ($key in @('DcimDirectory', 'PlanPath')) {
    $path = [string]$settings[$key]
    if ([string]::IsNullOrWhiteSpace($path)) { throw "$key must contain a valid path." }
    if (-not [IO.Path]::IsPathRooted($path)) { $path = Join-Path $PSScriptRoot $path }
    $settings[$key] = [IO.Path]::GetFullPath($path)
}

foreach ($key in @('PhoneName', 'PhoneStorageName', 'PhoneDcimName', 'EnglishFont', 'EnglishHeadingFont', 'EnglishLogFont', 'ChineseFont')) {
    if ([string]::IsNullOrWhiteSpace([string]$settings[$key])) { throw "$key must not be empty." }
}
$settings.NasShare = ([string]$settings.NasShare).Trim()
$settings.BatchSize = [int]$settings.BatchSize
$settings.StallSeconds = [int]$settings.StallSeconds
if ($settings.BatchSize -lt 1 -or $settings.BatchSize -gt 100) { throw 'BatchSize must be between 1 and 100.' }
if ($settings.StallSeconds -lt 30 -or $settings.StallSeconds -gt 3600) { throw 'StallSeconds must be between 30 and 3600.' }
if ($settings.Language -notin @('en', 'zh-CN')) { throw 'Language must be en or zh-CN.' }

[pscustomobject]$settings
