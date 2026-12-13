param(
    [Parameter(Mandatory)][string]$SetupDirectory,
    [Parameter(Mandatory)][string]$PackageDirectory,
    [string]$SevenZipPath = (Join-Path $env:ProgramFiles '7-Zip\7z.exe')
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
$sevenZip = [IO.Path]::GetFullPath($SevenZipPath)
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
        $log = 'Microsoft-Windows-Windows Defender/Operational'
        $latest = Get-WinEvent -LogName $log -MaxEvents 1 -ErrorAction SilentlyContinue
        $after = if ($latest) { $latest.RecordId } else { 0 }
        $begin = (Get-Date).AddSeconds(-1)
        $scan = Start-Process -FilePath $command -ArgumentList "-Scan -ScanType 3 -File `"$path`"" -WindowStyle Hidden -PassThru -Wait
        if ($scan.ExitCode -ne 0) { throw "Defender exit $($scan.ExitCode) while scanning $part" }
        $deadline = (Get-Date).AddSeconds(20)
        do {
            Start-Sleep -Seconds 2
            $ids = @(Get-WinEvent -FilterHashtable @{
                LogName=$log; StartTime=$begin; Id=1000,1001,1002,1116,1117
            } -ErrorAction SilentlyContinue | Where-Object RecordId -gt $after | ForEach-Object Id)
            if ($ids -contains 1002 -or $ids -contains 1116 -or $ids -contains 1117) {
                throw "Defender detection or cancelled scan for $part (events: $ids)"
            }
        } until (($ids -contains 1000 -and $ids -contains 1001) -or (Get-Date) -ge $deadline)
        if ($ids -notcontains 1000 -or $ids -notcontains 1001) {
            throw "NICHT GEPRÜFT: Defender scan completion not verified for $part (events: $ids)"
        }
        Write-Host "DEFENDER SCAN COMPLETED $part (no finding in scan window)"
    }
} finally {
    if (Test-Path -LiteralPath $work) {
        $resolved = (Resolve-Path -LiteralPath $work).Path
        $parent = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).Path.TrimEnd('\') + '\'
        if ($resolved.StartsWith($parent, [StringComparison]::OrdinalIgnoreCase) -and
            [IO.Path]::GetFileName($resolved) -match '^viewer-scan-[0-9a-f]{32}$') {
            try { Remove-Item -LiteralPath $resolved -Recurse -Force -ErrorAction Stop }
            catch { Write-Warning "Die Scan-Kopie konnte nicht vollständig bereinigt werden: $resolved. Die Scanergebnisse bleiben unverändert." }
        }
    }
}

if (-not $status.RealTimeProtectionEnabled) {
    Write-Host 'Custom scans complete. Real-time protection was already off on this test host and was not changed. Repeat with active protection on the target Windows machine before release.'
}
