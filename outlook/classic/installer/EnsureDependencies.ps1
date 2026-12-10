<#
.SYNOPSIS
Checks and optionally downloads Windows runtime and validation dependencies
for BEE-SCHMIEDE E-Rechnung during setup.
#>
param(
    [Parameter(Mandatory)]
    [ValidateSet('runtime', 'validation')]
    [string]$Mode
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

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

function Invoke-DownloadFile([string]$Url, [string]$Destination, [string]$ExpectedSha256 = '') {
    $dir = Split-Path -Parent $Destination
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $tmp = "$Destination.part"
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    Invoke-WebRequest -Uri $Url -OutFile $tmp -UseBasicParsing -TimeoutSec 180
    if ($ExpectedSha256) {
        $actual = (Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($actual -ne $ExpectedSha256.ToLowerInvariant()) {
            Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
            throw "SHA-256 stimmt nicht überein für $Destination (erwartet: $ExpectedSha256, erhalten: $actual)."
        }
    }
    Move-Item -LiteralPath $tmp -Destination $Destination -Force
}

function Ensure-RuntimeDependencies {
    if (Test-DotNet48) {
        Write-Step "Microsoft .NET Framework 4.8 ist bereits installiert."
    } else {
        Write-Step "Microsoft .NET Framework 4.8 fehlt – lade offiziellen Installer..."
        $ndpExe = Join-Path $env:TEMP 'ndp48-web.exe'
        Invoke-DownloadFile 'https://go.microsoft.com/fwlink/?LinkId=2085155' $ndpExe
        Write-Step "Installiere .NET Framework 4.8 (ggf. Windows-Freigabe bestätigen)..."
        $proc = Start-Process -FilePath $ndpExe -ArgumentList '/passive /norestart' -PassThru -Wait
        Remove-Item -LiteralPath $ndpExe -Force -ErrorAction SilentlyContinue
        if (-not (Test-DotNet48)) {
            throw ".NET Framework 4.8 konnte nicht installiert werden (Exitcode: $($proc.ExitCode))."
        }
        Write-Step "Microsoft .NET Framework 4.8 wurde installiert."
    }

    $wv2 = Test-WebView2
    if ($wv2) {
        Write-Step "Microsoft Edge WebView2 Runtime ($wv2) ist bereits installiert."
    } else {
        Write-Step "Microsoft Edge WebView2 Runtime fehlt – lade offiziellen Bootstrapper..."
        $wv2Exe = Join-Path $env:TEMP 'MicrosoftEdgeWebview2Setup.exe'
        Invoke-DownloadFile 'https://go.microsoft.com/fwlink/p/?LinkId=2124703' $wv2Exe
        Write-Step "Installiere Microsoft Edge WebView2 Runtime..."
        $proc = Start-Process -FilePath $wv2Exe -ArgumentList '/silent /install' -PassThru -Wait
        Remove-Item -LiteralPath $wv2Exe -Force -ErrorAction SilentlyContinue
        $wv2After = Test-WebView2
        if (-not $wv2After) {
            throw "Microsoft Edge WebView2 Runtime konnte nicht installiert werden (Exitcode: $($proc.ExitCode))."
        }
        Write-Step "Microsoft Edge WebView2 Runtime ($wv2After) wurde installiert."
    }
}

function Get-JavaMajorVersion([string]$JavaExe) {
    if (-not (Test-Path -LiteralPath $JavaExe)) { return 0 }
    try {
        $out = & $JavaExe -version 2>&1 | Out-String
        if ($out -match 'version\s+"(\d+)(?:\.(\d+))?') {
            $major = [int]$Matches[1]
            if ($major -eq 1 -and $Matches[2]) { return [int]$Matches[2] }
            return $major
        }
    } catch {}
    return 0
}

function Ensure-ValidationDependencies {
    $valDir = Join-Path $env:LOCALAPPDATA 'BeeSchmiede\EInvoiceViewer\Validation'
    New-Item -ItemType Directory -Path $valDir -Force | Out-Null

    # 1. Java 21 (JAVA_HOME)
    $javaHome = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'User')
    if (-not $javaHome) { $javaHome = $env:JAVA_HOME }
    $javaExe = if ($javaHome) { Join-Path $javaHome 'bin\java.exe' } else { '' }
    $localJdk = Join-Path $valDir 'jdk-21'
    $localJavaExe = Join-Path $localJdk 'bin\java.exe'

    if ((Get-JavaMajorVersion $javaExe) -ge 21) {
        Write-Step "Java >= 21 gefunden unter JAVA_HOME ($javaHome)."
    } elseif ((Get-JavaMajorVersion $localJavaExe) -ge 21) {
        Write-Step "Lokales JDK 21 gefunden ($localJdk) – setze JAVA_HOME."
        [Environment]::SetEnvironmentVariable('JAVA_HOME', $localJdk, 'User')
    } else {
        Write-Step "Java 21 fehlt – lade Eclipse Temurin JDK 21 (Windows x64)..."
        $jdkZip = Join-Path $env:TEMP 'temurin-jdk21-win64.zip'
        $jdkExtract = Join-Path $env:TEMP ('temurin-extract-' + [Guid]::NewGuid().ToString('N'))
        try {
            Invoke-DownloadFile 'https://api.adoptium.net/v3/binary/latest/21/ga/windows/x64/jdk/hotspot/normal/eclipse' $jdkZip
            Expand-Archive -LiteralPath $jdkZip -DestinationPath $jdkExtract -Force
            $inner = Get-ChildItem -LiteralPath $jdkExtract -Directory | Select-Object -First 1
            if (-not $inner -or -not (Test-Path -LiteralPath (Join-Path $inner.FullName 'bin\java.exe'))) {
                throw 'Entpacktes JDK 21 enthält kein bin\java.exe.'
            }
            if (Test-Path -LiteralPath $localJdk) { Remove-Item -LiteralPath $localJdk -Recurse -Force }
            Move-Item -LiteralPath $inner.FullName -Destination $localJdk
            [Environment]::SetEnvironmentVariable('JAVA_HOME', $localJdk, 'User')
            Write-Step "JDK 21 installiert und JAVA_HOME gesetzt."
        } finally {
            Remove-Item -LiteralPath $jdkZip -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $jdkExtract) { Remove-Item -LiteralPath $jdkExtract -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }

    # 2. KoSIT Validator 1.6.3
    $kositJar = Join-Path $valDir 'validator-1.6.3-standalone.jar'
    $kositHash = '799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9'
    if ((Test-Path -LiteralPath $kositJar) -and ((Get-FileHash -LiteralPath $kositJar -Algorithm SHA256).Hash.ToLowerInvariant() -eq $kositHash)) {
        Write-Step "KoSIT Validator 1.6.3 ist bereits vorhanden."
    } else {
        Write-Step "Lade KoSIT Validator 1.6.3..."
        Invoke-DownloadFile 'https://github.com/itplr-kosit/validator/releases/download/v1.6.3/validator-1.6.3-standalone.jar' $kositJar $kositHash
        Write-Step "KoSIT Validator 1.6.3 verifiziert."
    }

    # 3. XRechnung-Konfiguration 2026-08-31
    $xrDir = Join-Path $valDir 'XRechnung'
    $xrScenarios = Join-Path $xrDir 'scenarios.xml'
    $xrScenariosHash = '3e8161a39dfaa6aea4d990b279aab848be4f4c6169e820f354a159bda7693fb0'
    if ((Test-Path -LiteralPath $xrScenarios) -and ((Get-FileHash -LiteralPath $xrScenarios -Algorithm SHA256).Hash.ToLowerInvariant() -eq $xrScenariosHash)) {
        Write-Step "XRechnung-Regelwerk 2026-08-31 ist bereits vorhanden."
    } else {
        Write-Step "Lade XRechnung-Regelwerk 2026-08-31..."
        $xrZip = Join-Path $env:TEMP 'xrechnung-config-2026-08-31.zip'
        $xrHash = '2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8'
        try {
            Invoke-DownloadFile 'https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/download/v2026-08-31/xrechnung-3.0.2-validator-configuration-2026-08-31.zip' $xrZip $xrHash
            if (Test-Path -LiteralPath $xrDir) { Remove-Item -LiteralPath $xrDir -Recurse -Force }
            Expand-Archive -LiteralPath $xrZip -DestinationPath $xrDir -Force
            Write-Step "XRechnung-Regelwerk entpackt und verifiziert."
        } finally {
            Remove-Item -LiteralPath $xrZip -Force -ErrorAction SilentlyContinue
        }
    }

    # 4. veraPDF 1.30.4 (cli-1.30.4.jar)
    $veraJar = Join-Path $valDir 'cli-1.30.4.jar'
    $veraJarHash = '61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac'
    if ((Test-Path -LiteralPath $veraJar) -and ((Get-FileHash -LiteralPath $veraJar -Algorithm SHA256).Hash.ToLowerInvariant() -eq $veraJarHash)) {
        Write-Step "veraPDF 1.30.4 ist bereits vorhanden."
    } else {
        Write-Step "Lade veraPDF 1.30.4..."
        $veraZip = Join-Path $env:TEMP 'verapdf-1.30.4.zip'
        $veraZipHash = '04415ef3f149526a3048b9889723e81320ddf013bd891bcc7f0f297f3eadcc23'
        $veraExtract = Join-Path $env:TEMP ('verapdf-extract-' + [Guid]::NewGuid().ToString('N'))
        try {
            Invoke-DownloadFile 'https://software.verapdf.org/rel/1.30/verapdf-greenfield-1.30.4-installer.zip' $veraZip $veraZipHash
            Expand-Archive -LiteralPath $veraZip -DestinationPath $veraExtract -Force
            $installerJar = Get-ChildItem -LiteralPath $veraExtract -Recurse -Filter 'verapdf-izpack-installer-1.30.4.jar' -File | Select-Object -First 1
            if ($installerJar) {
                $veraInstalled = Join-Path $veraExtract 'installed'
                $javaForVera = if (Test-Path -LiteralPath $localJavaExe) { $localJavaExe } elseif ($javaExe -and (Test-Path -LiteralPath $javaExe)) { $javaExe } else { 'java.exe' }
                $autoXml = Join-Path $veraExtract 'auto-install.xml'
                $xmlBody = @"
<AutomatedInstallation langpack="eng">
  <com.izforge.izpack.panels.htmlhello.HTMLHelloPanel id="welcome"/>
  <com.izforge.izpack.panels.target.TargetPanel id="install_dir">
    <installpath>$veraInstalled</installpath>
  </com.izforge.izpack.panels.target.TargetPanel>
  <com.izforge.izpack.panels.packs.PacksPanel id="sdk_pack_select">
    <pack index="0" name="veraPDF GUI" selected="false"/>
    <pack index="1" name="veraPDF CLI" selected="true"/>
    <pack index="2" name="veraPDF Documentation" selected="false"/>
    <pack index="3" name="veraPDF Sample Plugins" selected="false"/>
  </com.izforge.izpack.panels.packs.PacksPanel>
  <com.izforge.izpack.panels.install.InstallPanel id="install"/>
  <com.izforge.izpack.panels.finish.FinishPanel id="finish"/>
</AutomatedInstallation>
"@
                Set-Content -LiteralPath $autoXml -Value $xmlBody -Encoding UTF8
                $proc = Start-Process -FilePath $javaForVera -ArgumentList @('-jar', "`"$($installerJar.FullName)`"", "`"$autoXml`"") -PassThru -Wait -WindowStyle Hidden
                if ($proc.ExitCode -ne 0) {
                    throw "veraPDF-Installer meldete Exitcode $($proc.ExitCode)."
                }
            }
            $cli = Get-ChildItem -LiteralPath $veraExtract -Recurse -Filter 'cli-1.30.4.jar' -File | Select-Object -First 1
            if (-not $cli) { throw 'cli-1.30.4.jar wurde im veraPDF-Paket nicht gefunden.' }
            $actualJarHash = (Get-FileHash -LiteralPath $cli.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($actualJarHash -ne $veraJarHash) {
                throw "SHA-256 von cli-1.30.4.jar stimmt nicht überein."
            }
            Copy-Item -LiteralPath $cli.FullName -Destination $veraJar -Force
            Write-Step "veraPDF 1.30.4 verifiziert."
        } finally {
            Remove-Item -LiteralPath $veraZip -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $veraExtract) { Remove-Item -LiteralPath $veraExtract -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
}

if ($Mode -eq 'runtime') {
    Ensure-RuntimeDependencies
} else {
    Ensure-ValidationDependencies
}
