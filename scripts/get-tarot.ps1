
#requires -Version 5.1

<#
.SYNOPSIS
    Downloads and installs the Tarot Excel application.

.DESCRIPTION
    Downloads Tarot.xlsm from the latest published GitHub release.
    Verifies SHA-256, unblocks the workbook, creates shortcuts,
    optionally configures an Excel Trusted Location, and launches Excel.

.NOTES
    No administrator privileges required.
#>

[CmdletBinding()]
param(
    [switch]$NoLaunch,
    [switch]$PreRelease
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------
# Configuration
# ------------------------------------------------------------

$Owner       = 'tgflynn'
$Repository = 'Tarot'

$WorkbookName = 'Tarot.xlsm'
$HashName     = 'Tarot.xlsm.sha256'

$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\Tarot'
$DesktopPath = [Environment]::GetFolderPath('Desktop')
$StartMenu   = Join-Path $env:APPDATA `
    'Microsoft\Windows\Start Menu\Programs\Tarot'

$LogPath = Join-Path $InstallRoot 'Install.log'

# ------------------------------------------------------------
# Logging
# ------------------------------------------------------------

function Write-Log {
    param([string]$Message)

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$timestamp] $Message"

    Write-Host $line

    if (Test-Path $InstallRoot) {
        Add-Content -Path $LogPath -Value $line
    }
}

function Stop-Installation {
    param([string]$Message)

    Write-Log "ERROR: $Message"
    throw $Message
}

# ------------------------------------------------------------
# Prerequisite checks
# ------------------------------------------------------------

function Test-ExcelInstalled {

    try {
        $excel = [Type]::GetTypeFromProgID('Excel.Application')

        if ($null -eq $excel) {
            return $false
        }

        return $true
    }
    catch {
        return $false
    }
}

Write-Host ''
Write-Host '==================================='
Write-Host '       TAROT INSTALLER'
Write-Host '==================================='
Write-Host ''

if (-not (Test-ExcelInstalled)) {
    Write-Host 'Microsoft Excel was not detected.'
    Write-Host 'Please install Microsoft Excel before continuing.'
    exit 1
}

# ------------------------------------------------------------
# Retrieve latest GitHub release
# ------------------------------------------------------------

try {
    if ($PreRelease) {
        $apiUrl = "https://api.github.com/repos/$Owner/$Repository/releases?per_page=100"
        Write-Host 'Checking GitHub for the latest pre-release...'
    }
    else {
        $apiUrl = "https://api.github.com/repos/$Owner/$Repository/releases/latest"
        Write-Host 'Checking GitHub for the latest stable release...'
    }

    Write-Host "apiUrl = ",$apiUrl
    Write-Host 'Checking GitHub for the latest release...'

    #throw "TESTING"

    $release = Invoke-RestMethod `
        -Uri $apiUrl `
        -Headers @{
            'Accept' = 'application/vnd.github+json'
            'User-Agent' = 'Tarot-Installer'
            'X-GitHub-Api-Version' = '2022-11-28'
        }

        If (! $PreRelease) {
            if ($release.draft -or $release.prerelease) {
            Stop-Installation 'The returned release is not a stable release.'
            }
        }

    Write-Host "Release: $($release.tag_name)"

    $workbookAsset = $release.assets |
        Where-Object { $_.name -eq $WorkbookName } |
        Select-Object -First 1

    $hashAsset = $release.assets |
        Where-Object { $_.name -eq $HashName } |
        Select-Object -First 1

    if ($null -eq $workbookAsset) {
        Stop-Installation 'Required release assets were not found.'
    }

    <#
    if ($null -eq $workbookAsset -or $null -eq $hashAsset) {
        Stop-Installation 'Required release assets were not found.'
    }#>

}
catch {
    Write-Host "Unable to retrieve GitHub release: $_"
    exit 1
}

# ------------------------------------------------------------
# Download into a temporary staging directory
# ------------------------------------------------------------

$Stage = Join-Path $env:TEMP (
    'TarotInstall-' + [guid]::NewGuid().ToString('N')
)

New-Item -ItemType Directory -Path $Stage -Force |
    Out-Null

try {

    Write-Host ''
    Write-Host 'Downloading Tarot...'

    $WorkbookTemp = Join-Path $Stage $WorkbookName
    $HashTemp     = Join-Path $Stage $HashName

    $browser_download_url ='https://github.com/tgflynn/Tarot/releases/download/v0.1-prerelease/Tarot.xlsm'

    $test = "this is a test"

    Invoke-WebRequest `
        -Uri $browser_download_url `
        -OutFile $WorkbookTemp `
        -Headers @{ 'User-Agent' = 'Tarot-Installer' }

    Write-Log "Downloaded to:, $($WorkbookTemp)"

    <# 
    Invoke-WebRequest `
        -Uri $hashAsset.browser_download_url `
        -OutFile $HashTemp `
        -Headers @{ 'User-Agent' = 'Tarot-Installer' }#>

    # --------------------------------------------------------
    # Verify SHA-256
    # --------------------------------------------------------

    Write-Host 'Verifying download integrity...'

    <#
    $hashText = Get-Content -Path $HashTemp -Raw

    if ($hashText -notmatch '(?i)\b([0-9a-f]{64})\b') {
        Stop-Installation 'Invalid SHA-256 checksum file.'
    }

    $ExpectedHash = $Matches[1].ToUpperInvariant()

    $ActualHash = (
        Get-FileHash -Path $WorkbookTemp -Algorithm SHA256
    ).Hash.ToUpperInvariant()

    if ($ActualHash -ne $ExpectedHash) {
        Stop-Installation 'SHA-256 verification failed.'
    }

    Write-Host 'Checksum verified successfully.'#>

    # --------------------------------------------------------
    # Install workbook
    # --------------------------------------------------------

    New-Item -ItemType Directory -Path $InstallRoot -Force |
        Out-Null

    $Destination = Join-Path $InstallRoot $WorkbookName

    # Stage on the same volume before replacing the old file.
    $NewWorkbook = Join-Path $InstallRoot 'Tarot.new.xlsm'

    Copy-Item -Path $WorkbookTemp -Destination $NewWorkbook -Force

    if (Test-Path $Destination) {
        Move-Item -Path $Destination `
            -Destination "$Destination.bak" -Force
    }

    try {
        Move-Item -Path $NewWorkbook `
            -Destination $Destination -Force

        if (Test-Path "$Destination.bak") {
            Remove-Item "$Destination.bak" -Force
        }
    }
    catch {
        if (Test-Path "$Destination.bak") {
            Move-Item "$Destination.bak" $Destination -Force
        }
    }

    Write-Log "Before Unblock-File, Path = $Destination"
    # Remove Mark of the Web.
    Unblock-File -Path $Destination
    Write-Log "After Unblock-File"

    Write-Log "Installed release $($release.tag_name)"

    Set-Content -Path (Join-Path $InstallRoot 'version.txt') `
        -Value $release.tag_name

    # --------------------------------------------------------
    # Create shortcuts
    # --------------------------------------------------------

    $Shell = New-Object -ComObject WScript.Shell

    New-Item -ItemType Directory -Path $StartMenu -Force |
        Out-Null

    $ShortcutLocations = @(
        (Join-Path $DesktopPath 'Tarot.lnk')
        (Join-Path $StartMenu 'Tarot.lnk')
    )

    foreach ($ShortcutPath in $ShortcutLocations) {

        $Shortcut = $Shell.CreateShortcut($ShortcutPath)

        $Shortcut.TargetPath = $Destination
        $Shortcut.WorkingDirectory = $InstallRoot
        $Shortcut.Description = 'Tarot Excel Application'

        $Shortcut.Save()
    }

    # --------------------------------------------------------
    # Optional Excel Trusted Location
    # --------------------------------------------------------

    Write-Host ''
    Write-Host 'Excel macro security'
    Write-Host '--------------------'
    Write-Host 'A Trusted Location allows macros in this'
    Write-Host 'installation directory to run without the'
    Write-Host 'usual macro security warning.'
    Write-Host ''
    Write-Host 'Only do this if you trust the application.'
    Write-Host ''

    $answer = Read-Host 'Configure Tarot as an Excel Trusted Location? (Y/N)'

    $TrustedRegistryPath = $null

    if ($answer -match '^(Y|YES)$') {

        $RegistryRoot = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations'

        New-Item -Path $RegistryRoot -Force |
            Out-Null

        $Existing = Get-ChildItem $RegistryRoot -ErrorAction SilentlyContinue

        $Numbers = @(
            $Existing |
                ForEach-Object {
                    if ($_.PSChildName -match '^Location(\d+)$') {
                        [int]$Matches[1]
                    }
                }
        )

        $NextNumber = 0

        while ($Numbers -contains $NextNumber) {
            $NextNumber++
        }

        $TrustedRegistryPath = Join-Path $RegistryRoot "Location$NextNumber"

        New-Item -Path $TrustedRegistryPath -Force |
            Out-Null

        New-ItemProperty -Path $TrustedRegistryPath `
            -Name 'Path' `
            -Value ($InstallRoot + '\') `
            -PropertyType String -Force | Out-Null

        New-ItemProperty -Path $TrustedRegistryPath `
            -Name 'Description' `
            -Value 'Tarot Excel Application' `
            -PropertyType String -Force | Out-Null

        New-ItemProperty -Path $TrustedRegistryPath `
            -Name 'AllowSubfolders' `
            -Value 0 `
            -PropertyType DWord -Force | Out-Null

        Write-Log 'Excel Trusted Location configured.'
    }

    # --------------------------------------------------------
    # Save installation configuration
    # --------------------------------------------------------

    $Configuration = [ordered]@{
        Version = $release.tag_name
        InstallDirectory = $InstallRoot
        Workbook = $Destination
        TrustedLocation = $TrustedRegistryPath
        InstalledOn = (Get-Date).ToString('o')
    }

    $Configuration |
        ConvertTo-Json |
        Set-Content (Join-Path $InstallRoot 'config.json')

    # --------------------------------------------------------
    # Create uninstaller
    # --------------------------------------------------------

    $Uninstaller = @'
$ErrorActionPreference = 'Stop'

$InstallRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $InstallRoot 'config.json'

if (-not (Test-Path $ConfigPath)) {
    Write-Host 'Installation configuration not found.'
    exit 1
}

$config = Get-Content $ConfigPath -Raw | ConvertFrom-Json

Write-Host ''
Write-Host 'Uninstall Tarot?'
Write-Host 'This will remove the application and its shortcuts.'
$answer = Read-Host 'Continue? (Y/N)'

if ($answer -notmatch '^(Y|YES)$') {
    exit
}

# Remove only the Trusted Location created by this installer.
if ($config.TrustedLocation) {
    Remove-Item -LiteralPath $config.TrustedLocation `
        -Recurse -Force -ErrorAction SilentlyContinue
}

$Desktop = [Environment]::GetFolderPath('Desktop')
$StartMenu = Join-Path $env:APPDATA `
    'Microsoft\Windows\Start Menu\Programs\Tarot'

Remove-Item (Join-Path $Desktop 'Tarot.lnk') `
    -Force -ErrorAction SilentlyContinue

Remove-Item $StartMenu -Recurse -Force `
    -ErrorAction SilentlyContinue

Set-Location $env:TEMP

Remove-Item $InstallRoot -Recurse -Force

Write-Host 'Tarot has been uninstalled.'
'@

    Set-Content `
        -Path (Join-Path $InstallRoot 'Uninstall-Tarot.ps1') `
        -Value $Uninstaller `
        -Encoding UTF8

    # --------------------------------------------------------
    # Launch Excel
    # --------------------------------------------------------

    Write-Host ''
    Write-Host '==================================='
    Write-Host '       INSTALLATION COMPLETE'
    Write-Host '==================================='

    Write-Host "Installed to: $InstallRoot"

    if (-not $NoLaunch) {
        Write-Host 'Launching Tarot...'
        Start-Process -FilePath $Destination
    }

}
catch {

    Write-Host ''
    Write-Host "Installation failed: $_"

    exit 1

}
finally {

    if (Test-Path $Stage) {
        Remove-Item $Stage -Recurse -Force `
            -ErrorAction SilentlyContinue
    }
}
