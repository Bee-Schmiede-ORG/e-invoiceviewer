<#
.SYNOPSIS
Verifies Windows runtime and offline validation dependencies
for BEE-SCHMIEDE E-Rechnung during setup without network calls
and without modifying JAVA_HOME or PATH.
#>
param(
    [Parameter(Mandatory)]
    [ValidateSet('runtime', 'validation')]
    [string]$Mode
)

$ErrorActionPreference = 'Stop'

function Write-Step([string]$Message) {
    Write-Host "[BEE-SCHMIEDE Setup] $Message"
}

function Test-DotNet48 {
    $key = 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full'
    if (-not (Test-Path -LiteralPath $key)) { return $false }
    $release = (Get-ItemProperty -LiteralPath $key -Name Release -ErrorAction SilentlyContinue).Release
    return ($null -ne $release -and [int]$release -ge 528040)
}

function Test-WebView2 {
    $guid = '{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
    $paths = @(
        "HKCU:\Software\Microsoft\EdgeUpdate\Clients\$guid",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\$guid",
        "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\$guid"
    )
    foreach ($p in $paths) {
        if (Test-Path -LiteralPath $p) {
            $pv = (Get-ItemProperty -LiteralPath $p -Name pv -ErrorAction SilentlyContinue).pv
            if (-not [string]::IsNullOrWhiteSpace($pv) -and $pv -ne '0.0.0.0') {
                return $pv
            }
        }
    }
    return $null
}

function Assert-Sha256([string]$Path, [string]$ExpectedSha256, [string]$Label) {
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "$Label fehlt unter $Path."
    }
    $actual = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($actual -ne $ExpectedSha256.ToLowerInvariant()) {
        throw "SHA-256 stimmt nicht überein für $Label (erwartet: $ExpectedSha256, erhalten: $actual)."
    }
}

function Verify-RuntimeDependencies {
    if (Test-DotNet48) {
        Write-Step "Microsoft .NET Framework 4.8 ist vorhanden."
    } else {
        throw "Microsoft .NET Framework 4.8 fehlt. Offline-Setup lädt keine Systemkomponenten nach."
    }

    $wv2 = Test-WebView2
    if ($wv2) {
        Write-Step "Microsoft Edge WebView2 Runtime ($wv2) ist vorhanden."
    } else {
        throw "Microsoft Edge WebView2 Runtime fehlt. Offline-Setup lädt keine Systemkomponenten nach."
    }
}

function Verify-ValidationDependencies {
    $valDir = Join-Path $env:LOCALAPPDATA 'BeeSchmiede\EInvoiceViewer\Validation'
    $javaExe = Join-Path $valDir 'jre-21\bin\java.exe'
    if (-not (Test-Path -LiteralPath $javaExe)) {
        throw "Private Java-21-Laufzeit fehlt unter $javaExe."
    }
    $psi = New-Object System.Diagnostics.ProcessStartInfo($javaExe, '-version')
    $psi.RedirectStandardError = $true
    $psi.RedirectStandardOutput = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $stderr = $proc.StandardError.ReadToEnd()
    $stdout = $proc.StandardOutput.ReadToEnd()
    $proc.WaitForExit()
    $out = "$stdout`n$stderr"
    if ($proc.ExitCode -ne 0 -or $out -notmatch 'version\s+"21\.') {
        throw "Private Java-21-Laufzeit konnte nicht gestartet werden."
    }
    Write-Step "Private Java-21-Laufzeit (ohne JAVA_HOME/PATH) verifiziert."

    Assert-Sha256 (Join-Path $valDir 'validator-1.6.3-standalone.jar') '799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9' 'KoSIT Validator 1.6.3'
    Assert-Sha256 (Join-Path $valDir 'XRechnung\scenarios.xml') '3e8161a39dfaa6aea4d990b279aab848be4f4c6169e820f354a159bda7693fb0' 'XRechnung-Regelwerk 2026-08-31'
    Assert-Sha256 (Join-Path $valDir 'cli-1.30.4.jar') '61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac' 'veraPDF 1.30.4'
    Assert-Sha256 (Join-Path $valDir 'Factur-X\ZUGFeRD-2.5.2-rules.zip') '5d54c34e4e07ead019f1831be232e1f1b1b4fe522545b0a5a7510fd93a1a6592' 'ZUGFeRD 2.5.2'
    Write-Step "Alle Offline-Prüfwerkzeuge und Regelwerke verifiziert."
}

if ($Mode -eq 'runtime') {
    Verify-RuntimeDependencies
} else {
    Verify-ValidationDependencies
}
