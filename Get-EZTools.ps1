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
	[string]$LogFile
)

# ================================
# BASIC SETUP
# ================================
$ErrorActionPreference = 'Stop'

if (-not (Test-Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

$JsonManifestFile = Join-Path $OutDir 'eztools.manifest.json'
$CsvManifestFile  = Join-Path $OutDir '!!!RemoteFileDetails.csv'
$SessionJsonFile  = Join-Path $OutDir 'eztools.session.json'

Write-Host '=== Get-EZTools Hybrid Downloader ===' -ForegroundColor Cyan
if ($DryRun) {
    Write-Host 'Dry-run mode ENABLED' -ForegroundColor Yellow
}
Write-Host "Output directory: $OutDir" -ForegroundColor DarkGray
Write-Host "NetVersion: $NetVersion (0=all, 4=.NET 4, 9=.NET 9)" -ForegroundColor DarkGray

# ================================
# LOGGING
# ================================
function Log {
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [Parameter()]
        [string]$Color = 'Gray'
    )

    $timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    $line = "[$timestamp] $Message"

    # Write to console unless Quiet mode is active
    if (-not $Quiet) {
        Write-Host $line -ForegroundColor $Color
    }

    # Write to log file if provided
    if ($LogFile) {
        try {
            Add-Content -Path $LogFile -Value $line
        }
        catch {
            Write-Host "Failed to write to log file {$LogFile}: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

# ================================
# PROXY CONFIG FOR IWR
# ================================
[hashtable]$IWRProxyConfig = @{}
if ($Proxy) {
    $IWRProxyConfig["Proxy"] = $Proxy
}
if ($ProxyCredential) {
    $IWRProxyConfig["ProxyCredential"] = $ProxyCredential
}
if ($ProxyUseDefaultCredentials) {
    $IWRProxyConfig["ProxyUseDefaultCredentials"] = $true
}

# ================================
# MANIFEST HELPERS
# ================================
function Load-JsonManifest {
    param(
        [string]$Path
    )

    if (-not (Test-Path $Path)) {
        Log "No existing JSON manifest found at $Path. A new one will be created." 'Yellow'
        return @{}
    }

    try {
        $json = Get-Content -Path $Path -Raw
        if (-not $json.Trim()) {
            Log "JSON manifest at $Path is empty. Starting fresh." 'Yellow'
            return @{}
        }
        $data = $json | ConvertFrom-Json
        $dict = @{}
        foreach ($item in $data) {
            $dict[$item.URL] = $item
        }
        Log "Loaded JSON manifest from $Path" 'DarkGray'
        return $dict
    }
    catch {
        Log "ERROR: Failed to load JSON manifest: $($_.Exception.Message). Starting fresh." 'Red'
        return @{}
    }
}

function Save-JsonManifest {
    param(
        [hashtable]$Manifest,
        [string]$Path
    )

    $list = foreach ($key in $Manifest.Keys) {
        $Manifest[$key]
    }

    $list | ConvertTo-Json -Depth 6 | Set-Content -Path $Path -Encoding UTF8
    Log "Saved JSON manifest to $Path" 'DarkGray'
}

function Load-CsvManifest {
    param(
        [string]$Path
    )

    if (-not (Test-Path $Path)) {
        Log "No existing CSV manifest found at $Path. It will be created after first run." 'DarkGray'
        return @()
    }

    try {
        $data = Import-Csv -Path $Path
        Log "Loaded CSV manifest from $Path" 'DarkGray'
        return $data
    }
    catch {
        Log "ERROR: Failed to load CSV manifest: $($_.Exception.Message). Ignoring CSV." 'Red'
        return @()
    }
}

function Save-CsvManifest {
    param(
        [System.Collections.IEnumerable]$Items,
        [string]$Path
    )

    $Items | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
    Log "Saved CSV manifest to $Path" 'DarkGray'
}

# ================================
# SCRAPE INDEX.MD AND BUILD WEB COLLECTION
# ================================
function Get-RemoteToolsFromMarkdown {
    param(
        [int]$NetVersion,
        [hashtable]$IWRProxyConfig
    )

    $URL = "https://raw.githubusercontent.com/EricZimmerman/ericzimmerman.github.io/master/index.md"
    Log "Fetching index.md from $URL" 'Cyan'

    $progressPreference = 'SilentlyContinue'
    try {
        $PageContent = (Invoke-WebRequest @IWRProxyConfig -Uri $URL -UseBasicParsing -ErrorAction Stop).Content
    }
    catch {
        $progressPreference = 'Continue'
        Log "ERROR: Failed to download index.md: $($_.Exception.Message)" 'Red'
        throw
    }
    $progressPreference = 'Continue'

    if (-not $PageContent) {
        Log "ERROR: index.md content is empty." 'Red'
        throw "Empty index.md"
    }

    $regex = [regex] '(?i)\b(https)://[-A-Z0-9+&@#/%?=~_|$!:,.;]*[A-Z0-9+&@#/%=~_|$].(zip|txt)'
    $matchdetails = $regex.Match($PageContent)

    $uniqueUrlhash = @{}
    $webKeyCollection = @()

    Log "Discovering available programs from index.md..." 'Green'
    $progressPreference = 'SilentlyContinue'

    while ($matchdetails.Success) {
        $rawUrl = $matchdetails.Value

        # Normalize to download.ericzimmermanstools.com
        $newUrl = $rawUrl.Replace('https://f001.backblazeb2.com/file/EricZimmermanTools/', 'https://download.ericzimmermanstools.com/')
        $newUrl = $newUrl.Replace('https://f001.backblazeb2.com/file/EricZimmermanTools', 'https://download.ericzimmermanstools.com')

        # Skip All.zip bundles
        if ($newUrl.EndsWith('All.zip') -or $newUrl.EndsWith('All_9.zip')) {
            $matchdetails = $matchdetails.NextMatch()
            continue
        }

        # Deduplicate
        if ($uniqueUrlhash.ContainsKey($newUrl)) {
            $matchdetails = $matchdetails.NextMatch()
            continue
        }

        $uniqueUrlhash[$newUrl] = $true

        $isNet9 = $newUrl.Contains('/net9/')

        # NetVersion filtering (mirror Eric's logic)
        if ($NetVersion -eq 4) {
            if (-not $newUrl.EndsWith("Get-ZimmermanTools.zip") -and $newUrl.Contains('/net9/')) {
                $matchdetails = $matchdetails.NextMatch()
                continue
            }
        }
        elseif ($NetVersion -eq 9) {
            if (-not $newUrl.EndsWith("Get-ZimmermanTools.zip") -and -not $newUrl.Contains('/net9/')) {
                $matchdetails = $matchdetails.NextMatch()
                continue
            }
        }
        # NetVersion 0 = all

        # HEAD request to get headers
        $headers = $null
        try {
            $response = Invoke-WebRequest @IWRProxyConfig -Uri $newUrl -UseBasicParsing -Method Head -ErrorAction Stop
            $headers = $response.Headers
        }
        catch {
            if ($_.Exception.Response -ne $null) {
                $statusCode = $_.Exception.Response.StatusCode.value__
                Log "HTTP error $statusCode for URL: $newUrl" 'Yellow'
                $matchdetails = $matchdetails.NextMatch()
                continue
            }
            else {
                Log "Network or connection error for URL: $newUrl. Error: $_" 'Yellow'
                $matchdetails = $matchdetails.NextMatch()
                continue
            }
        }

        $getUrl = $newUrl
        $etag   = $headers["ETag"]
        $size   = $headers["Content-Length"]

        # Name from URL
        $name = ([uri]$getUrl).Segments[-1]
        if ($isNet9) {
            $name = Split-Path $name -Leaf
        }

        $details = [PSCustomObject]@{
            Name   = [string]$name
            Hash   = [string]$etag
            URL    = [string]$getUrl
            Size   = [string]$size
            IsNet9 = [bool]$isNet9
        }

        $webKeyCollection += $details
        $matchdetails = $matchdetails.NextMatch()
    }

    $progressPreference = 'Continue'

    Log "Discovered $($webKeyCollection.Count) remote entries from index.md" 'Green'
    return $webKeyCollection
}

# ================================
# BUILD DOWNLOAD LIST
# ================================
function Build-DownloadList {
    param(
        [System.Collections.IEnumerable]$RemoteItems,
        [hashtable]$JsonManifest,
        [System.Collections.IEnumerable]$CsvManifest,
        [switch]$OnlyUpdated
    )

    $toDownload = @()

    # Build quick lookup from CSV (Eric-style)
    $csvByUrl = @{}
    foreach ($item in $CsvManifest) {
        $csvByUrl[$item.URL] = $item
    }

    foreach ($remote in $RemoteItems) {
        $url  = $remote.URL
        $hash = $remote.Hash

        $jsonEntry = $null
        if ($JsonManifest.ContainsKey($url)) {
            $jsonEntry = $JsonManifest[$url]
        }

        $csvEntry = $null
        if ($csvByUrl.ContainsKey($url)) {
            $csvEntry = $csvByUrl[$url]
        }

        $isNewOrChanged = $true

        if ($jsonEntry -and $jsonEntry.Hash -eq $hash) {
            $isNewOrChanged = $false
        }
        elseif (-not $jsonEntry -and $csvEntry -and $csvEntry.SHA1 -eq $hash) {
            # JSON missing, but CSV matches; treat as unchanged
            $isNewOrChanged = $false
        }

        if (-not $isNewOrChanged -and $OnlyUpdated) {
            continue
        }

        if ($isNewOrChanged) {
            $toDownload += $remote
        }
    }

    return $toDownload
}

# ================================
# DOWNLOAD SINGLE TOOL
# ================================
function Download-Tool {
    param(
        [Parameter(Mandatory)]
        [pscustomobject]$Tool,

        [Parameter(Mandatory)]
        [string]$OutDir,

        [Parameter(Mandatory)]
        [switch]$DryRun,

        [Parameter(Mandatory)]
        [hashtable]$IWRProxyConfig
    )

    $name   = $Tool.Name
    $url    = $Tool.URL
    $size   = [long]($Tool.Size -as [long])
    $isNet9 = [bool]$Tool.IsNet9

    $tempDest = $OutDir
    if ($isNet9) {
        $tempDest = Join-Path $tempDest 'net9'
        if (-not (Test-Path $tempDest)) {
            Log "Creating directory $tempDest" 'DarkGray'
            New-Item -ItemType Directory -Path $tempDest -Force | Out-Null
        }
    }

    $destFile = [IO.Path]::Combine($tempDest, $name)

    if ($DryRun) {
        $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
        Log "DRY-RUN: Would download $name (Size: $sizeNice) from $url" 'Yellow'
        return [PSCustomObject]@{
            Name   = $name
            URL    = $url
            Size   = $size
            IsNet9 = $isNet9
            Status = 'DryRun'
        }
    }

    $iwrParams = @{
        Uri             = $url
        OutFile         = $destFile
        UseBasicParsing = $true
        ErrorAction     = 'Stop'
    }
    foreach ($k in $IWRProxyConfig.Keys) {
        $iwrParams[$k] = $IWRProxyConfig[$k]
    }

    try {
        $progressPreference = 'SilentlyContinue'
        Invoke-WebRequest @iwrParams
        $progressPreference = 'Continue'

        $extraInfo = if ($isNet9) { ' (net9)' } else { '' }
        $sizeNice  = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }

        Log "Downloaded $name (Size: $sizeNice)$extraInfo" 'Green'

        if ($name.EndsWith('.zip')) {
            try {
                Microsoft.PowerShell.Archive\Expand-Archive -Path $destFile -DestinationPath $tempDest -Force
            }
            catch {
                Log ("ERROR expanding " + $name + ": " + $_.Exception.Message) "Red"
            }
            finally {
                if (Test-Path $destFile) {
                    Remove-Item -Path $destFile -Force
                }
            }
        }

        return [PSCustomObject]@{
            Name   = $name
            URL    = $url
            Size   = $size
            IsNet9 = $isNet9
            Status = 'Downloaded'
        }
    }
    catch {
        $progressPreference = 'Continue'
        Log ("ERROR downloading " + $name + " from " + $url + ": " + $_.Exception.Message) "Red"
        return [PSCustomObject]@{
            Name   = $name
            URL    = $url
            Size   = $size
            IsNet9 = $isNet9
            Status = 'Error'
        }
    }
}

# ================================
# MAIN FLOW
# ================================
# 1. Load manifests
$jsonManifest = Load-JsonManifest -Path $JsonManifestFile
$csvManifest  = Load-CsvManifest  -Path $CsvManifestFile

# 2. Discover remote tools
$remoteTools = Get-RemoteToolsFromMarkdown -NetVersion $NetVersion -IWRProxyConfig $IWRProxyConfig

if (-not $remoteTools -or $remoteTools.Count -eq 0) {
    Log "No remote tools discovered. Exiting." 'Red'
    exit 1
}

# 3. Build download list
$toDownload = Build-DownloadList -RemoteItems $remoteTools -JsonManifest $jsonManifest -CsvManifest $csvManifest -OnlyUpdated:$OnlyUpdated

if ($toDownload.Count -eq 0) {
    Log "All files current. Nothing to download." 'Green'
    if ($DryRun) {
        Log "Dry-run mode: no changes would be made." 'Yellow'
    }
    exit 0
}

Log "Files to process: $($toDownload.Count)" 'Cyan'

# 4. Download (parallel if PS7+)
$results = @()
$psMajor = $PSVersionTable.PSVersion.Major

$psMajor = $PSVersionTable.PSVersion.Major

if ($psMajor -ge 7 -and $MaxParallel -gt 1) {

    # ============================
    # PARALLEL MODE (PS7+ ONLY)
    # ============================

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

    # Quiet mode suppresses console output
    if (-not $using:Quiet) {
        Write-Host $line -ForegroundColor $Color
    }

    # Log file support inside parallel runspace
    if ($using:LogFile) {
        try {
            Add-Content -Path $using:LogFile -Value $line
        }
        catch {
            if (-not $using:Quiet) {
                Write-Host "Failed to write to log file $using:LogFile: $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}

        # Extract tool metadata
        $name   = $tool.Name
        $url    = $tool.URL
        $size   = [long]($tool.Size -as [long])
        $isNet9 = [bool]$tool.IsNet9

        # Determine destination directory
        $tempDest = $outDir
        if ($isNet9) {
            $tempDest = Join-Path $tempDest 'net9'
            if (-not (Test-Path $tempDest)) {
                LogLocal -Message ("Creating directory " + $tempDest) -Color 'DarkGray'
                New-Item -ItemType Directory -Path $tempDest -Force | Out-Null
            }
        }

        $destFile = [IO.Path]::Combine($tempDest, $name)

        # DRY RUN MODE
        if ($dryRun) {
            $sizeNice = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }
            LogLocal -Message ("DRY-RUN: Would download " + $name + " (Size: " + $sizeNice + ") from " + $url) -Color 'Yellow'

            return [PSCustomObject]@{
                Name   = $name
                URL    = $url
                Size   = $size
                IsNet9 = $isNet9
                Status = 'DryRun'
            }
        }

        # Build Invoke-WebRequest parameters
        $iwrParams = @{
            Uri             = $url
            OutFile         = $destFile
            UseBasicParsing = $true
            ErrorAction     = 'Stop'
        }
        foreach ($k in $proxyConfig.Keys) {
            $iwrParams[$k] = $proxyConfig[$k]
        }

        # DOWNLOAD
        try {
            $progressPreference = 'SilentlyContinue'
            Invoke-WebRequest @iwrParams
            $progressPreference = 'Continue'

            $extraInfo = if ($isNet9) { ' (net9)' } else { '' }
            $sizeNice  = if ($size -gt 0) { '{0:N0}' -f $size } else { 'Unknown' }

            LogLocal -Message ("Downloaded " + $name + " (Size: " + $sizeNice + ")" + $extraInfo) -Color 'Green'

            # ZIP extraction
            if ($name.EndsWith('.zip')) {
                try {
                    Microsoft.PowerShell.Archive\Expand-Archive -Path $destFile -DestinationPath $tempDest -Force
                }
                catch {
                    LogLocal -Message ("ERROR expanding " + $name + ": " + $_.Exception.Message) -Color 'Red'
                }
                finally {
                    if (Test-Path $destFile) {
                        Remove-Item -Path $destFile -Force
                    }
                }
            }

            return [PSCustomObject]@{
                Name   = $name
                URL    = $url
                Size   = $size
                IsNet9 = $isNet9
                Status = 'Downloaded'
            }
        }
        catch {
            $progressPreference = 'Continue'
            LogLocal -Message ("ERROR downloading " + $name + " from " + $url + ": " + $_.Exception.Message) -Color 'Red'

            return [PSCustomObject]@{
                Name   = $name
                URL    = $url
                Size   = $size
                IsNet9 = $isNet9
                Status = 'Error'
            }
        }

    } -ThrottleLimit $MaxParallel

}
else {

    # ============================
    # SEQUENTIAL MODE (PS5.1 OR MaxParallel=1)
    # ============================

    Log "Processing downloads sequentially" 'Cyan'

    foreach ($tool in $toDownload) {
        $results += Download-Tool -Tool $tool -OutDir $OutDir -DryRun:$DryRun -IWRProxyConfig $IWRProxyConfig
    }
}
# 5. Update manifests (JSON primary, CSV secondary)
if (-not $DryRun) {
    # Update JSON manifest
    foreach ($remote in $remoteTools) {
        $url = $remote.URL
        if (-not $jsonManifest.ContainsKey($url)) {
            $jsonManifest[$url] = [PSCustomObject]@{
                Name      = $remote.Name
                URL       = $remote.URL
                Hash      = $remote.Hash
                Size      = $remote.Size
                IsNet9    = $remote.IsNet9
                LastSeen  = (Get-Date)
                LastState = 'Unknown'
            }
        }
        else {
            $entry = $jsonManifest[$url]
            $entry.Name     = $remote.Name
            $entry.Hash     = $remote.Hash
            $entry.Size     = $remote.Size
            $entry.IsNet9   = $remote.IsNet9
            $entry.LastSeen = (Get-Date)
        }
    }

    # Apply status from results
    $resultsByUrl = @{}
    foreach ($r in $results) {
        $resultsByUrl[$r.URL] = $r
    }

    foreach ($url in $jsonManifest.Keys) {
        if ($resultsByUrl.ContainsKey($url)) {
            $jsonManifest[$url].LastState = $resultsByUrl[$url].Status
        }
    }

    Save-JsonManifest -Manifest $jsonManifest -Path $JsonManifestFile

    # Build CSV manifest from JSON (for compatibility)
    $csvItems = foreach ($entry in $jsonManifest.Values) {
        [PSCustomObject]@{
            Name = $entry.Name
            SHA1 = $entry.Hash
            URL  = $entry.URL
            Size = $entry.Size
            IsNet9 = $entry.IsNet9
        }
    }

    Save-CsvManifest -Items $csvItems -Path $CsvManifestFile
}
else {
    Log "Dry-run mode: manifests not updated." 'Yellow'
}

# 6. Optional session JSON export
if ($ExportJson) {
    $results | ConvertTo-Json -Depth 5 | Set-Content -Path $SessionJsonFile -Encoding UTF8
    Log "Exported session summary to $SessionJsonFile" 'Green'
}

Log '=== Get-EZTools Hybrid Downloader completed ===' 'Cyan'