$ErrorActionPreference = "Stop"
$OutputEncoding = [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$reportDir = Join-Path $projectRoot "reports"
$tmpDir = Join-Path $projectRoot ".tmp"
$nugetDir = Join-Path $projectRoot ".nuget\packages"

New-Item -ItemType Directory -Force -Path $reportDir, $tmpDir, $nugetDir | Out-Null

$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
$env:NUGET_PACKAGES = $nugetDir
$env:TEMP = $tmpDir
$env:TMP = $tmpDir

$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = [Security.Principal.WindowsPrincipal]::new($identity)
$isAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $isAdmin) {
    Write-Host "Need administrator permission, opening UAC..."
    $script = @"
`$OutputEncoding = [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()
Set-Location '$projectRoot'
`$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
`$env:NUGET_PACKAGES = '$nugetDir'
`$env:TEMP = '$tmpDir'
`$env:TMP = '$tmpDir'
`$runDir = Join-Path '$projectRoot' ('bin\Run-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Force -Path `$runDir | Out-Null
Write-Host "Build output: `$runDir"
& dotnet build -c Release -o `$runDir --verbosity minimal
`$runtimeConfig = Get-ChildItem -LiteralPath `$runDir -Filter '*.runtimeconfig.json' | Select-Object -First 1
if (-not `$runtimeConfig) { throw "Cannot find runtimeconfig.json in `$runDir" }
`$dllName = `$runtimeConfig.Name -replace '\.runtimeconfig\.json$', '.dll'
`$dllPath = Join-Path `$runDir `$dllName
Write-Host "Starting dashboard: `$dllPath"
& dotnet `$dllPath --reports '$reportDir' $($args -join ' ')
Read-Host 'Monitor stopped. Press Enter to close'
"@
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script))
    Start-Process powershell.exe -Verb RunAs -ArgumentList "-NoExit", "-ExecutionPolicy", "Bypass", "-EncodedCommand", $encoded
    exit
}

Set-Location $projectRoot
$runDir = Join-Path $projectRoot ("bin\Run-" + (Get-Date -Format "yyyyMMdd-HHmmss"))
New-Item -ItemType Directory -Force -Path $runDir | Out-Null
Write-Host "Build output: $runDir"
& dotnet build -c Release -o $runDir --verbosity minimal
$runtimeConfig = Get-ChildItem -LiteralPath $runDir -Filter "*.runtimeconfig.json" | Select-Object -First 1
if (-not $runtimeConfig) { throw "Cannot find runtimeconfig.json in $runDir" }
$dllName = $runtimeConfig.Name -replace "\.runtimeconfig\.json$", ".dll"
$dllPath = Join-Path $runDir $dllName
Write-Host "Starting dashboard: $dllPath"
& dotnet $dllPath --reports $reportDir @args
