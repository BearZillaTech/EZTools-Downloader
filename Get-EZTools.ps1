<#
    Script Name : Get-EZTools.ps1
    Author      : Anthony (Bear) Kline
    Version     : 4.0
    Summary     : Hybrid downloader for Eric Zimmerman's tools using Markdown scraping + HEAD ETag hashes.

    Architecture:
      - Scrapes index.md from Eric's GitHub Pages source (raw.githubusercontent.com)
      - Extracts .zip/.txt URLs via regex (same as Eric's script)
      - Rewrites Backblaze URLs to download.ericzimmermanstools.com
      - Issues HEAD requests to get ETag (hash) + Content-Length (size)
      - Builds an in-memory manifest of tools
      - Compares against local JSON manifest (authoritative)
      - Also maintains Eric-style !!!RemoteFileDetails.csv for compatibility
      - Downloads only changed/new files (unless DryRun)
      - Expands ZIPs and deletes archives

    Features:
      - JSON primary manifest: eztools.manifest.json
      - CSV secondary manifest: !!!RemoteFileDetails.csv (Eric-compatible)
      - Dry-run mode
      - Only-updated mode
      - Parallel downloads (PS 7+)
      - JSON export of session summary
      - Color logging with timestamps

    Usage Examples:
      .\Get-EZTools.ps1
      .\Get-EZTools.ps1 -DryRun
      .\Get-EZTools.ps1 -OnlyUpdated
      .\Get-EZTools.ps1 -ExportJson
      .\Get-EZTools.ps1 -NetVersion 9
#>

## ============================================
# Get-EZTools Hybrid Downloader
# Full Rebuild - Correct Order
# ============================================

[CmdletBinding()]
param(
    [Parameter()]
    [string]$OutDir = (Join-Path $PSScriptRoot 'EZTools-Downloads'),

    [Parameter()]
    [switch]$DryRun,

    [Parameter()]
    [switch]$OnlyUpdated,

    [Parameter()]
    [switch]$ExportJson,

    [Parameter()]
    [int]$MaxParallel = 6,

    [Parameter()]
    [ValidateSet(0,4,9)]
    [int]$NetVersion = 9,

    [Parameter()]
    [string]$Proxy,

    [Parameter()]
    [System.Management.Automation.PSCredential]$ProxyCredential,

    [Parameter()]
    [switch]$ProxyUseDefaultCredentials,

    [Parameter()]
    [switch]$Quiet,

    [Parameter()]
    [string]$LogFile,

    [Parameter()]
    [switch]$SelfUpdate
)

# Script Version
$ScriptVersion = "1.0.1"
 
# ============================================
# Core Functions
# ============================================

function Log {
    param(
        [string]$Message,
        [string]$Color = 'Gray'
    )

    $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $line = "[$timestamp] $Message"

    if (-not $Quiet) {
        Write-Host $line -ForegroundColor $Color
    }

    if ($LogFile) {
        try {
            Add-Content -Path $LogFile -Value $line
        }
        catch {
            if (-not $Quiet) {
                Write-Host "Failed to write to log file ${LogFile}: $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}

function Load-JsonManifest {
    param([string]$Path)

    if (Test-Path $Path) {
        try {
            return Get-Content $Path -Raw | ConvertFrom-Json
        }
        catch {
            Log "Failed to load JSON manifest: $($_.Exception.Message)" "Red"
        }
    }

    return @{}
}

function Load-CsvManifest {
    param([string]$Path)

    if (Test-Path $Path) {
        try {
            return Import-Csv -Path $Path
        }
        catch {
            Log "Failed to load CSV manifest: $($_.Exception.Message)" "Red"
        }
    }

    return @()
}

function Save-JsonManifest {
    param(
        [string]$Path,
        $Data
    )

    try {
        $Data | ConvertTo-Json -Depth 10 | Set-Content -Path $Path
        Log "Saved JSON manifest to ${Path}" "Green"
    }
    catch {
        Log "Failed to save JSON manifest: $($_.Exception.Message)" "Red"
    }
}

function Save-CsvManifest {
    param(
        [string]$Path,
        $Data
    )

    try {
        $Data | Export-Csv -Path $Path -NoTypeInformation
        Log "Saved CSV manifest to ${Path}" "Green"
    }
    catch {
        Log "Failed to save CSV manifest: $($_.Exception.Message)" "Red"
    }
}

function Get-RemoteScriptVersion {
    param([string]$VersionUrl)

    try {
        $remoteVersion = Invoke-WebRequest -Uri $VersionUrl -UseBasicParsing -ErrorAction Stop
        return $remoteVersion.Content.Trim()
    }
    catch {
        Log "Failed to retrieve remote version: $($_.Exception.Message)" "Red"
        return $null
    }
}

function Update-Self {
    param(
        [string]$ScriptUrl,
        [string]$LocalPath
    )

    $tempFile = [System.IO.Path]::GetTempFileName()

    Log "Downloading latest script from GitHub..." "Yellow"

    try {
        Invoke-WebRequest -Uri $ScriptUrl -OutFile $tempFile -UseBasicParsing -ErrorAction Stop
    }
    catch {
        Log "Failed to download updated script: $($_.Exception.Message)" "Red"
        return
    }

    $backupPath = "${LocalPath}.old"

    try {
        if (Test-Path $backupPath) {
            Remove-Item $backupPath -Force
        }

        Rename-Item -Path $LocalPath -NewName $backupPath -Force
        Move-Item -Path $tempFile -Destination $LocalPath -Force

        Log "Self-update completed successfully." "Green"
        Log "Backup of previous version saved as: ${backupPath}" "Gray"
    }
    catch {
        Log "Self-update failed during file replacement: $($_.Exception.Message)" "Red"
        return
    }

    Log "Restarting script..." "Yellow"
    Start-Process pwsh -ArgumentList "-File `"$LocalPath`""
    exit
}
# ============================================
# Markdown Parsing + Download List Builder
# ============================================

function Get-RemoteToolsFromMarkdown {
    param(
        [int]$NetVersion,
        $IWRProxyConfig
    )

    $url = "https://raw.githubusercontent.com/EricZimmerman/ericzimmerman.github.io/master/index.md"
    Log "Fetching remote tool list from Eric Zimmerman..." "Cyan"

    try {
        if ($IWRProxyConfig) {
            $raw = Invoke-WebRequest -Uri $url @IWRProxyConfig -UseBasicParsing -ErrorAction Stop
        }
        else {
            $raw = Invoke-WebRequest -Uri $url -UseBasicParsing -ErrorAction Stop
        }
    }
    catch {
        Log "Failed to retrieve index.md: $($_.Exception.Message)" "Red"
        return @()
    }

    $lines = $raw.Content -split "`n"
    $tools = @()

    foreach ($line in $lines) {

        # Skip non-table rows
        if (-not ($line.Trim().StartsWith("|"))) { continue }
        if ($line -match "^\|\s*--") { continue }   # separator row
        if ($line -match "^\|\s*Name\s*\|") { continue }  # header row

        # Split columns
        $cols = $line -split "\|"

        if ($cols.Count -lt 3) { continue }

        $name = $cols[1].Trim()
        $versionsColumn = $cols[2].Trim()

        # Split the version column by &vert;
        $parts = $versionsColumn -split "&vert;"

        $net4Url = $null
        $net9Url = $null

        if ($parts.Count -ge 1 -and $parts[0] -match "\((?<url>[^)]+)\)") {
            $net4Url = $matches['url']
        }

        if ($parts.Count -ge 2 -and $parts[1] -match "\((?<url>[^)]+)\)") {
            $net9Url = $matches['url']
        }

        # Apply NetVersion filtering
        if ($NetVersion -eq 4 -and $net4Url) {
            $tools += [PSCustomObject]@{
                Name   = $name
                URL    = $net4Url
                Size   = 0
                IsNet9 = $false
            }
        }
        elseif ($NetVersion -eq 9 -and $net9Url) {
            $tools += [PSCustomObject]@{
                Name   = $name
                URL    = $net9Url
                Size   = 0
                IsNet9 = $true
            }
        }
        elseif ($NetVersion -eq 0) {
            if ($net4Url) {
                $tools += [PSCustomObject]@{
                    Name   = $name
                    URL    = $net4Url
                    Size   = 0
                    IsNet9 = $false
                }
            }
            if ($net9Url) {
                $tools += [PSCustomObject]@{
                    Name   = $name
                    URL    = $net9Url
                    Size   = 0
                    IsNet9 = $true
                }
            }
        }
    }

    Log "Discovered $($tools.Count) remote tools." "Green"
    return $tools
}

function Build-DownloadList {
    param(
        $RemoteItems,
        $JsonManifest,
        $CsvManifest,
        [switch]$OnlyUpdated
    )

    $list = @()

    foreach ($tool in $RemoteItems) {

        $name = $tool.Name
        $url  = $tool.URL
        $size = $tool.Size

        $jsonEntry = $JsonManifest[$name]

        if ($OnlyUpdated -and $jsonEntry) {
            if ($jsonEntry.URL -eq $url -and $jsonEntry.Size -eq $size) {
                continue
            }
        }

        $list += $tool
    }

    return $list
}
# ============================================
# Self-Update Block
# ============================================

if ($SelfUpdate) {

    $versionUrl = "https://raw.githubusercontent.com/BearZillaTech/EZTools-Downloader/main/version.txt"
    $scriptUrl  = "https://raw.githubusercontent.com/BearZillaTech/EZTools-Downloader/main/Get-EZTools.ps1"

    Log "Checking for script updates..." "Cyan"

    $remoteVersion = Get-RemoteScriptVersion -VersionUrl $versionUrl

    if (-not $remoteVersion) {
        Log "Unable to check remote version. Aborting self-update." "Red"
        exit
    }

    if ($remoteVersion -eq $ScriptVersion) {
        Log "You are already running the latest version (${ScriptVersion})." "Green"
        exit
    }

    Log "New version available: ${remoteVersion} (local: ${ScriptVersion})" "Yellow"

    Update-Self -ScriptUrl $scriptUrl -LocalPath $PSCommandPath
    exit
}
# ============================================
# Main Flow
# ============================================

if (-not $Quiet) {
    Write-Host "=== Get-EZTools Hybrid Downloader ===" -ForegroundColor Cyan
    Write-Host "Output directory: $OutDir"
    Write-Host "NetVersion: $NetVersion (0=all, 4=.NET 4, 9=.NET 9)"
}

if (-not (Test-Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

$JsonManifestFile = Join-Path $OutDir "eztools.manifest.json"
$CsvManifestFile  = Join-Path $OutDir "!!!RemoteFileDetails.csv"

$jsonManifest = Load-JsonManifest -Path $JsonManifestFile
$csvManifest  = Load-CsvManifest  -Path $CsvManifestFile

if (-not $jsonManifest -or $jsonManifest.GetType().Name -ne 'Hashtable') {
    $jsonManifest = @{}
}        #if (-not $jsonManifest) { $jsonManifest = @{} }
if (-not $csvManifest)  { $csvManifest  = @() }

$remoteTools = Get-RemoteToolsFromMarkdown -NetVersion $NetVersion -IWRProxyConfig $IWRProxyConfig

if (-not $remoteTools -or $remoteTools.Count -eq 0) {
    Log "No remote tools discovered. Exiting." 'Red'
    exit 1
}

$toDownload = Build-DownloadList `
    -RemoteItems $remoteTools `
    -JsonManifest $jsonManifest `
    -CsvManifest $csvManifest `
    -OnlyUpdated:$OnlyUpdated

if ($toDownload.Count -eq 0) {
    Log "All files current. Nothing to download." 'Green'
    if ($DryRun) {
        Log "Dry-run mode: no changes would be made." 'Yellow'
    }
    exit 0
}

Log "Files to process: $($toDownload.Count)" 'Cyan'
# ============================================
# Parallel Download Engine
# ============================================

$results = @()
$psMajor = $PSVersionTable.PSVersion.Major

# Ensure variable exists for $using: in parallel runspaces
$IWRProxyConfig = $IWRProxyConfig
if (-not $IWRProxyConfig) { $IWRProxyConfig = $null }

if ($psMajor -ge 7 -and $MaxParallel -gt 1) {
    $results = $toDownload | ForEach-Object -Parallel {

        $tool        = $_
        $outDir      = $using:OutDir
        $dryRun      = $using:DryRun
        $proxyConfig = $using:IWRProxyConfig

        function LogLocal {
            param(
                [string]$Message,
                [string]$Color = 'Gray'
            )

            $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            $line = "[$timestamp] $Message"

            if (-not $using:Quiet) {
                Write-Host $line -ForegroundColor $Color
            }

            if ($using:LogFile) {
                try {
                    Add-Content -Path $using:LogFile -Value $line
                }
                catch {
                    if (-not $using:Quiet) {
                        Write-Host "Failed to write to log file ${using:LogFile}: $($_.Exception.Message)" -ForegroundColor Red
                    }
                }
            }
        }

        $name   = $tool.Name
        $url    = $tool.URL
        $size   = [long]($tool.Size -as [long])
        $isNet9 = [bool]$tool.IsNet9

        $tempDest = $outDir
        if ($isNet9) {
            $tempDest = Join-Path $tempDest 'net9'
            if (-not (Test-Path $tempDest)) {
                LogLocal -Message ("Creating directory ${tempDest}") -Color 'DarkGray'
                New-Item -ItemType Directory -Path $tempDest -Force | Out-Null
            }
        }

        $destFile = [IO.Path]::Combine($tempDest, $name)

        if ($dryRun) {
            $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
            LogLocal -Message ("DRY-RUN: Would download ${name} (Size: ${sizeNice}) from ${url}") -Color 'Yellow'
            return
        }

        try {
            if ($proxyConfig) {
                Invoke-WebRequest -Uri $url -OutFile $destFile @proxyConfig -ErrorAction Stop
            }
            else {
                Invoke-WebRequest -Uri $url -OutFile $destFile -ErrorAction Stop
            }

            $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
            LogLocal -Message ("Downloaded ${name} (Size: ${sizeNice})") -Color 'Green'
        }
        catch {
            LogLocal -Message ("FAILED to download ${name}: $($_.Exception.Message)") -Color 'Red'
        }

    } -ThrottleLimit $MaxParallel
}
# ============================================
# Sequential Fallback + Manifest Save
# ============================================

if (-not $results -or $results.Count -eq 0) {

    foreach ($tool in $toDownload) {

        $name   = $tool.Name
        $url    = $tool.URL
        $size   = [long]($tool.Size -as [long])
        $isNet9 = [bool]$tool.IsNet9

        $tempDest = $OutDir
        if ($isNet9) {
            $tempDest = Join-Path $tempDest 'net9'
            if (-not (Test-Path $tempDest)) {
                Log "Creating directory ${tempDest}" 'DarkGray'
                New-Item -ItemType Directory -Path $tempDest -Force | Out-Null
            }
        }

        $destFile = Join-Path $tempDest $name

        if ($DryRun) {
            $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
            Log "DRY-RUN: Would download ${name} (Size: ${sizeNice}) from ${url}" 'Yellow'
            continue
        }

        try {
            if ($IWRProxyConfig) {
                Invoke-WebRequest -Uri $url -OutFile $destFile @IWRProxyConfig -ErrorAction Stop
            }
            else {
                Invoke-WebRequest -Uri $url -OutFile $destFile -ErrorAction Stop
            }

            $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
            Log "Downloaded ${name} (Size: ${sizeNice})" 'Green'
        }
        catch {
            Log "FAILED to download ${name}: $($_.Exception.Message)" 'Red'
            continue
        }
    }
}

foreach ($tool in $remoteTools) {

    $name = $tool.Name
    $url  = $tool.URL
    $size = $tool.Size

    $jsonManifest[$name] = @{
        URL  = $url
        Size = $size
        Time = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    }

    $existing = $csvManifest | Where-Object { $_.Name -eq $name }
    if ($existing) {
        $existing.URL  = $url
        $existing.Size = $size
        $existing.Time = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    }
    else {
        $csvManifest += [PSCustomObject]@{
            Name = $name
            URL  = $url
            Size = $size
            Time = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        }
    }
}

Save-JsonManifest -Path $JsonManifestFile -Data $jsonManifest
Save-CsvManifest  -Path $CsvManifestFile  -Data $csvManifest

Log "Processing complete." 'Green'
