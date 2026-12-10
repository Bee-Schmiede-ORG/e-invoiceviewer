param(
    [Parameter(Mandatory)][string]$SetupDirectory,
    [Parameter(Mandatory)][string]$PackageDirectory
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Verified-Artifact([string]$Directory, [string]$Pattern) {
    $items = @(Get-ChildItem -LiteralPath $Directory -Filter $Pattern -File)
    if ($items.Count -ne 1) { throw "Expected one artifact for $Pattern, found $($items.Count)" }
    $file = $items[0]
    $digest = ((Get-Content -LiteralPath ($file.FullName + '.sha256') -Raw).Trim() -split '\s+')[0]
    $actual = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
    if ($digest -notmatch '^[0-9a-f]{64}$' -or $digest -ne $actual) { throw "SHA-256 mismatch: $($file.Name)" }
    Write-Host "SHA256 $actual $($file.Name)"
    return $file
}

$status = Get-MpComputerStatus
$status | Select-Object AMRunningMode, AMServiceEnabled, AntivirusEnabled, RealTimeProtectionEnabled, AMEngineVersion, AntivirusSignatureVersion | Format-List | Out-Host
if (-not $status.AMServiceEnabled -or -not $status.AntivirusEnabled -or $status.AMRunningMode -ne 'Normal') {
    throw 'NICHT GEPRÜFT: Microsoft Defender Antivirus is not active in normal mode. Protection not changed.'
}

$root = Join-Path $env:ProgramData 'Microsoft\Windows Defender\Platform'
$command = Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
    Sort-Object Name -Descending | ForEach-Object { Join-Path $_.FullName 'MpCmdRun.exe' } |
    Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $command) { $command = Join-Path $env:ProgramFiles 'Windows Defender\MpCmdRun.exe' }
$signature = Get-AuthenticodeSignature -LiteralPath $command
if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch 'Microsoft') { throw 'Defender command signature invalid' }

$exe = Verified-Artifact $SetupDirectory 'viewer-*-setup.exe'
$zip = Verified-Artifact $PackageDirectory 'viewer-*-windows.zip'
$sevenZip = Join-Path $env:ProgramFiles '7-Zip\7z.exe'
if (-not (Test-Path -LiteralPath $sevenZip)) { throw 'NICHT GEPRÜFT: 7-Zip from the Windows test environment is missing' }
$work = Join-Path ([IO.Path]::GetTempPath()) ('viewer-scan-' + [Guid]::NewGuid().ToString('N'))
try {
    $unpackedSetup = Join-Path $work 'setup-extracted'
    $unpackedZip = Join-Path $work 'native-payload'
    New-Item -ItemType Directory -Path (Join-Path $work 'installer') -Force | Out-Null
    Copy-Item -LiteralPath $exe.FullName -Destination (Join-Path $work 'installer')
    Expand-Archive -LiteralPath $zip.FullName -DestinationPath $unpackedZip
    & $sevenZip x $exe.FullName "-o$unpackedSetup" -y | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Installer extraction failed: $LASTEXITCODE" }
    if (@(Get-ChildItem -LiteralPath $unpackedSetup -Recurse -Filter 'OutlookPreview.exe').Count -lt 2) {
        throw 'The extracted installer does not contain both OutlookPreview.exe payloads'
    }
    foreach ($part in @('installer', 'setup-extracted', 'native-payload')) {
        $path = Join-Path $work $part
        Write-Host "SCAN $part"
        $begin = Get-Date
        & $command -Scan -ScanType 3 -File $path | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "Defender exit $LASTEXITCODE while scanning $part" }
        $ids = @(Get-WinEvent -FilterHashtable @{
            LogName='Microsoft-Windows-Windows Defender/Operational'; StartTime=$begin; Id=1000,1001,1002,1116,1117
        } -ErrorAction SilentlyContinue | ForEach-Object Id)
        if ($ids -contains 1116 -or $ids -contains 1117 -or $ids -contains 1002 -or $ids -notcontains 1000 -or $ids -notcontains 1001) {
            throw "Defender detection, cancelled scan or unverified scan completion for $part"
        }
        Write-Host "DEFENDER SCAN COMPLETED $part (no finding in scan window)"
    }
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
}

if (-not $status.RealTimeProtectionEnabled) {
    Write-Host 'Custom scans complete. Real-time protection was already off on this test host and was not changed. Repeat with active protection on the target Windows machine before release.'
}
