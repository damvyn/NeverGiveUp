<#
.SYNOPSIS
    Connection test for all packagers: version detection, download link, link health.
.DESCRIPTION
    Runs every packager (New-*.ps1, Test-*Package.ps1) in its own child PowerShell process with
    mocked package-library cmdlets. Nothing is uploaded and no install script is generated.

    How it works:
    - Get-Software is mocked: it records Vendor/Product/Version and the script's $productVersion /
      $downloadUrl / $DownloadLink, then reports "already present", so the packager takes its normal
      "no changes" path (exit / return / continue) before it downloads anything.
    - New-Software, CheckOut-Software, Upload-SoftwareFile, CheckIn-Software, New-SoftwareScript ...
      are mocked to throw (safety net).
    - Invoke-WebRequest is proxied to record URIs used with -OutFile (fallback download link).
    - TEMP/TMP of the child process point to a private folder. Packagers that must download the
      installer to read its version (EXE VersionInfo) download there; the folder is removed afterwards.
    - The detected link is checked with HEAD (fallback: GET Range 0-0, headers only). Nothing is saved.

    Result: JSON array with Product, Version, DownloadUrl (link detected by the packager), Result (OK/Warn/Fail), HttpStatus, ResolvedUrl (after redirects), ...
    Exit code 1 when at least one packager failed (for Task Scheduler / CI).

    Packagers that pick the download link only after the library check get a second pass for that
    version: Get-Software reports "not present", the first Invoke-WebRequest -OutFile is recorded and
    aborted before any byte is downloaded, New-Software & Co stay blocked.

    Unchanged download (-StatePath): packagers that download the installer before the library check
    (version read from the media, e.g. Navisworks Freedom, 1.35 GB) skip the download when the link
    is the one stored in the state and HEAD still reports the same Content-Length and ETag /
    Last-Modified. The stored version is reported again (row Cached = true). Anything else (new link,
    other headers, HEAD refused, no state) downloads as usual. Content-Length / ETag / Last-Modified
    are reported only for these packagers (row Fetched = true or Cached = true).

    Known limits:
    - Microsoft 365 packagers are excluded by default (-Exclude): they download Office via ODT.
    - Downloads made with WebClient / BITS / external tools are not intercepted, only Invoke-WebRequest
      and Save-Module (PSGallery package URL).
    - When GH_API_TOKEN is set (GitHub Actions), it is added to the packagers' api.github.com calls
      (rate limit 1000/h instead of 60/h per IP).
.PARAMETER Path
    Folder with the packagers. Default: ..\packagers (checkout of the packager repo).
.PARAMETER Include
    File name patterns to test.
.PARAMETER Exclude
    File name patterns to skip. Default: Microsoft 365 packagers.
.PARAMETER OutputPath
    JSON file (array of results, rewritten after each packager). Default: ConnectionTest-yyyyMMdd-HHmm.json in the current folder.
.PARAMETER StatePath
    Optional state/versions.json (read only): enables skipping unchanged downloads, see above.
.PARAMETER ThrottleLimit
    Packagers tested at the same time (runspace pool; each packager still runs in its own child
    process with its own TEMP folder). 1 = one after another.
.PARAMETER TimeoutSec
    Max run time of one packager.
.PARAMETER PowerShellExe
    PowerShell used to run packagers. Default: Windows PowerShell 5.1.
.EXAMPLE
    .\Invoke-PackageConnectionTest.ps1
.EXAMPLE
    .\Invoke-PackageConnectionTest.ps1 -Path C:\Packagers -Include New-GitPackage.ps1, New-TeraCopyPackage.ps1 -OutputPath D:\Reports\pkg.json
.EXAMPLE
    Task Scheduler action:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\NeverGiveUp\scripts\Invoke-PackageConnectionTest.ps1 -Path C:\Packagers -OutputPath D:\Reports\ConnectionTest.json
.NOTES
    AUTHOR:             damvyn
    HISTORY:
        [2026-12-10]    v.1.0   init
        [2026-12-10]    v.1.1   moved to NeverGiveUp; GitHub token for api.github.com; Save-Module
        [2026-12-11]    v.1.2   -StatePath: skip unchanged downloads made before the library check
        [2026-12-12]    v.1.3   -ThrottleLimit: packagers tested in parallel (runspace pool)
#>

[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot '..\packagers'),
    [string[]]$Include = @('New-*.ps1', 'Test-*Package.ps1'),
    [string[]]$Exclude = @('New-Microsoft365*', 'New-Microsoft65*'),
    [string]$OutputPath = (Join-Path (Get-Location) ("ConnectionTest-{0:yyyyMMdd-HHmm}.json" -f (Get-Date))),
    [string]$StatePath,
    [ValidateRange(1, 16)][int]$ThrottleLimit = 4,
    [int]$TimeoutSec = 600,
    [string]$PowerShellExe = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
# TLS 1.3 when the OS/.NET supports it (some CDNs refuse 1.2-only clients from .NET Framework)
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]'Tls13' } catch { }
Add-Type -AssemblyName System.Net.Http


#region bootstrap that runs inside the child process
$bootstrap = @'
param([string]$ScriptPath, [string]$ResultFile, [string]$Target, [string]$KnownFile)

# Pass 1 (no -Target): Get-Software says "already present" for every version.
# Pass 2 (-Target <version>): when pass 1 gave no working link (link picked after the library check,
#   or the variable holds a template / base URL).
#   Get-Software says "not present" for that version; the first -OutFile download is recorded
#   and aborted before any byte is fetched; New-Software & Co stay blocked.
# 'function:global:X' as a provider path does not mean global scope: define functions as code
function New-GlobalFunction {
    param([string]$Name, [string]$Body)
    . ([scriptblock]::Create("function global:$Name {`n$Body`n}"))
}

$global:__pctOutFileUris = New-Object System.Collections.Generic.List[string]
$global:__pctResultFile = $ResultFile
$global:__pctTarget = $Target
$global:__pctPassThrough = $false
$global:__pctUserAgent = $null
# links stored in the state for this packager: Url, ContentLength, ETag, LastModified, Product, Vendor, Version
$global:__pctKnown = @()
if ($KnownFile -and (Test-Path -LiteralPath $KnownFile)) {
    $global:__pctKnown = @(Get-Content -LiteralPath $KnownFile -Raw -Encoding UTF8 | ConvertFrom-Json)
}

# Stored link whose file did not change (same URL, Content-Length and ETag / Last-Modified), else nothing
function global:Get-PctUnchangedLink {
    param([string]$Uri)
    $known = $global:__pctKnown | Where-Object { $_.Url -eq $Uri } | Select-Object -First 1
    if (-not $known -or -not $known.ContentLength -or -not ($known.ETag -or $known.LastModified)) { return }
    try {
        # module-qualified: bypasses the proxy and its download hook
        $head = Microsoft.PowerShell.Utility\Invoke-WebRequest -Uri $Uri -Method Head -UseBasicParsing -TimeoutSec 60
    } catch { return }
    $h = $head.Headers
    if ("$($h['Content-Length'])" -ne "$($known.ContentLength)") { return }
    if ($known.ETag -and "$($h['ETag'])" -ne $known.ETag) { return }
    if ($known.LastModified -and "$($h['Last-Modified'])" -ne $known.LastModified) { return }
    $known
}

function global:Register-PctRequest {
    param($BoundParameters)
    # GitHub API: add the workflow token (shared runner IPs hit the anonymous limit quickly)
    if ($env:GH_API_TOKEN) {
        try { $apiHost = ([uri][string]$BoundParameters['Uri']).Host } catch { $apiHost = $null }
        if ($apiHost -eq 'api.github.com') {
            $headers = @{}
            if ($BoundParameters['Headers']) { foreach ($k in $BoundParameters['Headers'].Keys) { $headers[$k] = $BoundParameters['Headers'][$k] } }
            if (-not ($headers.Keys | Where-Object { $_ -eq 'Authorization' })) { $headers['Authorization'] = "Bearer $env:GH_API_TOKEN" }
            $BoundParameters['Headers'] = $headers
        }
    }
    if ($BoundParameters['UserAgent']) { $global:__pctUserAgent = [string]$BoundParameters['UserAgent'] }
    if (-not $BoundParameters.ContainsKey('OutFile')) { return }
    Register-PctDownload -Uri ([string]$BoundParameters['Uri'])
}

# Ends the packager once the harness has what it needs. Not 'throw': a packager calling
# Invoke-WebRequest -ErrorAction Ignore / SilentlyContinue swallows a throw from the proxy and downloads anyway.
# Exit code 3; the harness removes the private TEMP folder.
function global:Stop-PctPackager {
    param([string]$Reason)
    [Console]::Error.WriteLine("PKGTEST_STOP: $Reason")
    [Environment]::Exit(3)
}

function global:Register-PctDownload {
    param([string]$Uri, [switch]$NoCache)
    $uri = $Uri
    $global:__pctOutFileUris.Add($uri)
    if ($global:__pctPassThrough) {
        [pscustomobject]@{ Type = 'download'; Target = $global:__pctTarget; Uri = $uri; UserAgent = $global:__pctUserAgent } |
            ConvertTo-Json -Compress | Out-File -FilePath $global:__pctResultFile -Append -Encoding utf8
        Stop-PctPackager 'download intercepted'
    }
    if (-not $global:__pctTarget -and -not $NoCache) {
        # pass 1 download before the library check: the packager reads its version from the media
        $known = Get-PctUnchangedLink -Uri $uri
        if ($known) {
            [pscustomobject]@{ Type = 'cached'; Uri = $uri; Product = $known.Product; Vendor = $known.Vendor; Version = $known.Version } |
                ConvertTo-Json -Compress | Out-File -FilePath $global:__pctResultFile -Append -Encoding utf8
            Stop-PctPackager 'download link and file unchanged since the last run'
        }
        [pscustomobject]@{ Type = 'fetched'; Uri = $uri } |
            ConvertTo-Json -Compress | Out-File -FilePath $global:__pctResultFile -Append -Encoding utf8
    }
}

function global:Get-Software {
    param(
        [string]$Vendor, [string]$Product, [string]$Version, [string]$SoftwareLibraryApiKey,
        [Parameter(ValueFromRemainingArguments = $true)]$Rest
    )
    $plainVersion = ($Version -replace '\s*\(AutoPackaged\)\s*$', '').Trim()
    if ($global:__pctTarget) {
        if ($plainVersion -eq $global:__pctTarget) { $global:__pctPassThrough = $true; return 'null' }
        return 'PKGTEST_EXISTS'
    }
    $vals = @{}
    foreach ($name in 'productVersion', 'downloadUrl', 'DownloadLink') {
        $v = Get-Variable -Name $name -ValueOnly -ErrorAction Ignore
        if ($null -ne $v) { $vals[$name] = (@($v) | ForEach-Object { "$_" }) -join ' ' }
    }
    [pscustomobject]@{
        Vendor         = $Vendor
        Product        = $Product
        LibraryVersion  = $Version
        productVersion = $vals['productVersion']
        downloadUrl    = $vals['downloadUrl']
        DownloadLink   = $vals['DownloadLink']
        OutFileUris    = @($global:__pctOutFileUris)
        UserAgent      = $global:__pctUserAgent
    } | ConvertTo-Json -Compress -Depth 3 | Out-File -FilePath $ResultFile -Append -Encoding utf8
    # anything but 'null' means "version already in the library" -> packager stops on its own
    return 'PKGTEST_EXISTS'
}

foreach ($cmd in 'New-Software', 'Set-Software', 'Remove-Software', 'CheckOut-Software', 'CheckIn-Software',
                 'Upload-SoftwareFile', 'New-SoftwareScript', 'Set-SoftwareScript') {
    New-GlobalFunction -Name $cmd -Body "throw 'PKGTEST_BLOCKED: $cmd must not be called'"
}

# Invoke-WebRequest / Invoke-RestMethod proxies: GitHub token, record the URI of every download (-OutFile)
foreach ($cmdName in 'Invoke-WebRequest', 'Invoke-RestMethod') {
    $meta = New-Object System.Management.Automation.CommandMetadata (Get-Command "Microsoft.PowerShell.Utility\$cmdName")
    $proxy = [System.Management.Automation.ProxyCommand]::Create($meta)
    $hook = "begin`n{`n    Register-PctRequest `$PSBoundParameters"
    $proxy = [regex]::new('(?m)^begin\s*\r?\n?\s*\{').Replace($proxy, $hook, 1)
    New-GlobalFunction -Name $cmdName -Body $proxy
}

# Save-Module (PSGallery): never save, record the package URL
function global:Save-Module {
    param(
        [Parameter(ValueFromPipeline = $true)]$InputObject, [string[]]$Name, $RequiredVersion,
        [Parameter(ValueFromRemainingArguments = $true)]$Rest
    )
    process {
        $n = if ($InputObject) { $InputObject.Name } else { @($Name)[0] }
        $v = if ($InputObject) { $InputObject.Version } else { $RequiredVersion }
        Register-PctDownload -Uri "https://www.powershellgallery.com/api/v2/package/$n/$v" -NoCache
        throw 'PKGTEST_STOP: Save-Module intercepted'
    }
}

# Aliases win over functions and cmdlets, and a module import (e.g. PowerShellGet after Find-Module,
# or a library module) does not replace them: route every mocked name through an alias.
foreach ($cmd in 'Get-Software', 'New-Software', 'Set-Software', 'Remove-Software', 'CheckOut-Software',
                 'CheckIn-Software', 'Upload-SoftwareFile', 'New-SoftwareScript', 'Set-SoftwareScript',
                 'Invoke-WebRequest', 'Invoke-RestMethod', 'Save-Module') {
    New-GlobalFunction -Name "PCT-$cmd" -Body (Get-Command -Name $cmd -CommandType Function).ScriptBlock.ToString()
    Set-Alias -Name $cmd -Value "PCT-$cmd" -Scope Global -Force
}

try {
    & $ScriptPath -SoftwareLibraryApiKey 'CONNECTION-TEST'
    exit 0
}
catch {
    [Console]::Error.WriteLine("PACKAGER ERROR: $($_.Exception.Message)")
    exit 2
}
'@
#endregion bootstrap


function Test-DownloadLink {
    param([string]$Url, [string]$UserAgent)

    $result = [ordered]@{ HttpStatus = $null; FinalUrl = $Url; ContentType = $null; ContentLength = $null; ETag = $null; LastModified = $null; Error = $null }
    $client = $null
    try {
        $handler = New-Object System.Net.Http.HttpClientHandler
        $handler.AllowAutoRedirect = $true
        $handler.MaxAutomaticRedirections = 20
        $client = New-Object System.Net.Http.HttpClient($handler)
        $client.Timeout = [TimeSpan]::FromSeconds(60)
        # same User-Agent as the packager: some vendors answer 403 to unknown clients
        if (-not $UserAgent) { $UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) PackageConnectionTest/1.0' }
        $null = $client.DefaultRequestHeaders.TryAddWithoutValidation('User-Agent', $UserAgent)

        $response = $null
        foreach ($method in 'HEAD', 'GET') {
            $request = New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::new($method), $Url)
            if ($method -eq 'GET') { $request.Headers.Range = New-Object System.Net.Http.Headers.RangeHeaderValue(0, 0) }
            if ($response) { $response.Dispose() }
            $response = $client.SendAsync($request, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
            if ($response.IsSuccessStatusCode) { break }
        }
        $result.HttpStatus = [int]$response.StatusCode
        $result.FinalUrl = $response.RequestMessage.RequestUri.AbsoluteUri
        $content = $response.Content.Headers
        if ($content.ContentType) { $result.ContentType = $content.ContentType.MediaType }
        if ($content.ContentRange -and $content.ContentRange.Length) { $result.ContentLength = $content.ContentRange.Length }
        elseif ($content.ContentLength -gt 1) { $result.ContentLength = $content.ContentLength }
        # raw header text: compared as-is with the HEAD answer in the child process
        $values = $null
        if ($response.Headers.TryGetValues('ETag', [ref]$values)) { $result.ETag = @($values)[0] }
        $values = $null
        if ($content.TryGetValues('Last-Modified', [ref]$values)) { $result.LastModified = @($values)[0] }
        $response.Dispose()
    }
    catch {
        $e = $_.Exception
        while ($e.InnerException) { $e = $e.InnerException }
        $result.Error = $e.Message
    }
    finally { if ($client) { $client.Dispose() } }
    [pscustomobject]$result
}


function Get-LinkVerdict {
    param([string]$Url, [string]$UserAgent)
    $link = Test-DownloadLink -Url $Url -UserAgent $UserAgent
    $verdict = 'OK'; $problem = $null
    if ($link.Error) { $verdict = 'Fail'; $problem = "Link check failed: $($link.Error)" }
    elseif ($link.HttpStatus -lt 200 -or $link.HttpStatus -ge 400) { $verdict = 'Fail'; $problem = "HTTP $($link.HttpStatus)" }
    elseif ($link.ContentType -like 'text/html*') { $verdict = 'Warn'; $problem = 'Link returns an HTML page, not a file' }
    $link | Add-Member -NotePropertyName Url -NotePropertyValue $Url -PassThru |
        Add-Member -NotePropertyName Verdict -NotePropertyValue $verdict -PassThru |
        Add-Member -NotePropertyName Problem -NotePropertyValue $problem -PassThru
}


function Invoke-Packager {
    param([System.IO.FileInfo]$Script, [string]$BootstrapPath, [string]$WorkRoot, [string]$Target, [string]$KnownFile)

    $tempDir = Join-Path $WorkRoot ([guid]::NewGuid().Guid)
    $null = New-Item -Path $tempDir -ItemType Directory -Force
    $resultFile = Join-Path $WorkRoot "$([guid]::NewGuid().Guid).json"

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $PowerShellExe
    $psi.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -ScriptPath "{1}" -ResultFile "{2}"' -f $BootstrapPath, $Script.FullName, $resultFile
    if ($Target) { $psi.Arguments += ' -Target "{0}"' -f $Target }
    if ($KnownFile) { $psi.Arguments += ' -KnownFile "{0}"' -f $KnownFile }
    $psi.WorkingDirectory = $tempDir
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['TEMP'] = $tempDir
    $psi.EnvironmentVariables['TMP'] = $tempDir

    $out = [pscustomobject]@{ ExitCode = $null; StdOut = ''; StdErr = ''; Calls = @(); TimedOut = $false }
    try {
        $proc = [System.Diagnostics.Process]::Start($psi)
        $stdout = $proc.StandardOutput.ReadToEndAsync()
        $stderr = $proc.StandardError.ReadToEndAsync()
        if (-not $proc.WaitForExit($TimeoutSec * 1000)) {
            $out.TimedOut = $true
            & taskkill.exe /PID $proc.Id /T /F 2>&1 | Out-Null
            $null = $proc.WaitForExit(30000)
        }
        $out.ExitCode = if ($proc.HasExited) { $proc.ExitCode } else { $null }
        $out.StdOut = $stdout.GetAwaiter().GetResult()
        $out.StdErr = $stderr.GetAwaiter().GetResult()
        if (Test-Path -LiteralPath $resultFile) {
            $out.Calls = @(Get-Content -LiteralPath $resultFile -Encoding UTF8 | Where-Object { $_.Trim() } | ForEach-Object { $_ | ConvertFrom-Json })
        }
    }
    finally {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction Ignore
        Remove-Item -LiteralPath $resultFile -Force -ErrorAction Ignore
    }
    $out
}


function Get-ErrorText {
    param($Run)
    if ($Run.TimedOut) { return "Timed out after $TimeoutSec s" }
    $lines = @(($Run.StdErr -split '\r?\n') | Where-Object { $_.Trim() -and $_ -notmatch '^\s*(\+|At |CategoryInfo|FullyQualifiedErrorId)' })
    $line = $lines | Where-Object { $_ -like 'PACKAGER ERROR:*' } | Select-Object -Last 1
    if (-not $line) { $line = $lines | Select-Object -Last 1 }
    if (-not $line) { $line = (($Run.StdOut -split '\r?\n') | Where-Object { $_.Trim() } | Select-Object -Last 1) }
    if (-not $line) { $line = "Packager stopped (exit code $($Run.ExitCode)) before the library check" }
    $line = ($line -replace '^PACKAGER ERROR:\s*', '').Trim()
    if ($line.Length -gt 500) { $line = $line.Substring(0, 500) + ' ...' }
    $line
}


# One packager: child process run(s), link checks, result rows.
# Runs in a runspace of the pool: uses only its parameters, the functions above,
# $TimeoutSec and $PowerShellExe (passed to the pool's session state).
function Test-Packager {
    param([System.IO.FileInfo]$Script, [string]$BootstrapPath, [string]$WorkRoot, [object[]]$KnownLinks)

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $rows = New-Object System.Collections.Generic.List[object]
    $knownFile = $null
    $known = @($knownLinks | Where-Object Script -eq $script.Name)
    if ($known) {
        $knownFile = Join-Path $workRoot "$([guid]::NewGuid().Guid)-known.json"
        ConvertTo-Json -InputObject $known -Depth 3 | Set-Content -LiteralPath $knownFile -Encoding UTF8
    }
    try { $run = Invoke-Packager -Script $script -BootstrapPath $bootstrapPath -WorkRoot $workRoot -KnownFile $knownFile }
    catch { $run = [pscustomobject]@{ ExitCode = $null; StdOut = ''; StdErr = "PACKAGER ERROR: Test harness failed: $($_.Exception.Message)"; Calls = @(); TimedOut = $false } }
    if ($knownFile) { Remove-Item -LiteralPath $knownFile -Force -ErrorAction Ignore }

    # Get-Software is called twice per version (AutoPackaged + manual): one row per product version
    $calls = @($run.Calls | Where-Object { -not $_.Type } | Group-Object { "$($_.Product)|$($_.productVersion)|$($_.downloadUrl)|$($_.DownloadLink)" } |
        ForEach-Object { $_.Group | Sort-Object { $_.LibraryVersion.Length } | Select-Object -First 1 })
    # downloads made before the library check: skipped (link and file unchanged) or really fetched
    $fetched = @($run.Calls | Where-Object { $_.Type -eq 'fetched' } | ForEach-Object { $_.Uri })
    $cached = @($run.Calls | Where-Object { $_.Type -eq 'cached' }) | Select-Object -First 1
    if (-not $calls -and $cached) {
        # report the stored version as if the packager had detected it
        $calls = @([pscustomobject]@{
            Product = $cached.Product; Vendor = $cached.Vendor; LibraryVersion = $cached.Version
            productVersion = $cached.Version; downloadUrl = $cached.Uri; DownloadLink = $null
            OutFileUris = @(); UserAgent = $null; Cached = $true
        })
    }
    if (-not $calls) { $calls = @($null) }

    foreach ($call in $calls) {
        $row = [ordered]@{
            Product = $null; Version = $null; DownloadUrl = $null; Result = 'Fail'; HttpStatus = $null
            Vendor = $null; LibraryVersion = $null; ResolvedUrl = $null; ContentType = $null; ContentLength = $null
            ETag = $null; LastModified = $null; Fetched = $false; Cached = $false
            Script = $script.Name; DurationSec = $null; Error = $null
        }
        if (-not $call) {
            $row.Error = Get-ErrorText $run
        }
        else {
            $row.Product = $call.Product
            $row.Vendor = $call.Vendor
            $row.LibraryVersion = $call.LibraryVersion
            $row.Version = if ($call.productVersion) { $call.productVersion } else {
                ($call.LibraryVersion -replace '\s*\(AutoPackaged\)\s*$', '' -replace '\s+x(64|86)$', '').Trim()
            }

            # download link: script variable first, then the last real download (-OutFile)
            $candidates = @($call.downloadUrl, $call.DownloadLink) | Where-Object { $_ -match '^https?://' -and $_ -notmatch '^https://api\.github\.com/' }
            # base URL + file name in two variables (e.g. $DownloadUrl + ... = $DownloadLink): take the complete one
            $source = $candidates | Where-Object { $c = $_; -not ($candidates | Where-Object { $_ -ne $c -and $_.StartsWith($c) }) } | Select-Object -First 1
            if (-not $source) { $source = @($call.OutFileUris) | Where-Object { $_ -match '^https?://' } | Select-Object -Last 1 }

            $problems = @()
            # dotted number, optionally with a vendor prefix ending in '_' and a '-<build>' suffix,
            # or two such versions joined by ' - ' (Portal format of some packagers), e.g.
            # 1.2.3 | 2026.07-1 (Anaconda) | py314_26.10.0-0 (Miniconda) | 1.30.320 - 2026.1205.334.0 (Winget)
            $versionPart = '([A-Za-z]+\d*_)?\d+(\.\d+)+(-\d+)?'
            if ($row.Version -notmatch "^$versionPart( - $versionPart)?$") { $problems += "Unexpected version '$($row.Version)'" }

            $link = if ($source) { Get-LinkVerdict -Url $source -UserAgent $call.UserAgent }
            if ((-not $link -or $link.Verdict -ne 'OK') -and -not $call.Cached) {
                # pass 2: let this version through, take the URL the packager really downloads
                $target = ($call.LibraryVersion -replace '\s*\(AutoPackaged\)\s*$', '').Trim()
                $download = $null
                try {
                    $run2 = Invoke-Packager -Script $script -BootstrapPath $bootstrapPath -WorkRoot $workRoot -Target $target
                    $download = @($run2.Calls | Where-Object { $_.Type -eq 'download' -and $_.Target -eq $target }) | Select-Object -First 1
                } catch { }
                if ($download.Uri -and $download.Uri -ne $source) {
                    $link2 = Get-LinkVerdict -Url $download.Uri -UserAgent $download.UserAgent
                    $rank = @{ OK = 0; Warn = 1; Fail = 2 }
                    if (-not $link -or $rank[$link2.Verdict] -le $rank[$link.Verdict]) { $link = $link2 }
                }
            }

            if (-not $link) {
                $problems += 'Download link not detected'
                $row.Result = 'Fail'
            }
            else {
                $row.DownloadUrl = $link.Url
                $row.HttpStatus = $link.HttpStatus
                $row.ResolvedUrl = $link.FinalUrl
                $row.ContentType = $link.ContentType
                $row.ContentLength = $link.ContentLength
                $row.Result = $link.Verdict
                if ($link.Problem) { $problems += $link.Problem }
                # file headers only for downloads before the library check (state uses them to skip the next one)
                $row.Cached = [bool]$call.Cached
                $row.Fetched = $fetched -contains $link.Url
                if ($row.Cached -or $row.Fetched) { $row.ETag = $link.ETag; $row.LastModified = $link.LastModified }
            }
            if ($row.Result -eq 'OK' -and $problems) { $row.Result = 'Warn' }
            if ($problems) { $row.Error = $problems -join '; ' }
        }
        $rows.Add([pscustomobject]$row)
    }

    foreach ($r in $rows) { $r.DurationSec = [math]::Round($sw.Elapsed.TotalSeconds, 1) }
    $rows.ToArray()
}


#region main
$scripts = Get-ChildItem -LiteralPath $Path -File |
    Where-Object {
        $name = $_.Name
        ($Include | Where-Object { $name -like $_ }) -and -not ($Exclude | Where-Object { $name -like $_ }) -and
        $_.FullName -ne $PSCommandPath
    } | Sort-Object Name

if (-not $scripts) { throw "No packagers found in $Path matching $($Include -join ', ')" }

$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) "PkgConnTest-$([guid]::NewGuid().Guid)"
$null = New-Item -Path $workRoot -ItemType Directory -Force
$bootstrapPath = Join-Path $workRoot 'bootstrap.ps1'
Set-Content -LiteralPath $bootstrapPath -Value $bootstrap -Encoding UTF8
if (Test-Path -LiteralPath $OutputPath) { Remove-Item -LiteralPath $OutputPath -Force }

# stored links with file headers (only packagers that download before the library check have them)
$knownLinks = @()
if ($StatePath -and (Test-Path -LiteralPath $StatePath)) {
    $stateProducts = (Get-Content -LiteralPath $StatePath -Raw -Encoding UTF8 | ConvertFrom-Json).products
    if ($stateProducts) {
        $knownLinks = @($stateProducts.PSObject.Properties.Value | Where-Object { $_.downloadUrl -and $_.contentLength -and ($_.etag -or $_.lastModified) } |
            ForEach-Object {
                [pscustomobject]@{
                    Script = $_.script; Url = $_.downloadUrl; ContentLength = $_.contentLength; ETag = $_.etag
                    LastModified = $_.lastModified; Product = $_.product; Vendor = $_.vendor; Version = $_.latest
                }
            })
    }
}

$rows = New-Object System.Collections.Generic.List[object]
$jobs = New-Object System.Collections.Generic.List[object]
$pool = $null
try {
    # Runspace pool: each packager still runs in its own child process (own TEMP); the runspaces wait
    # for it and check the links, so the limit is network and child processes, not this process.
    $iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    foreach ($name in 'Test-DownloadLink', 'Get-LinkVerdict', 'Invoke-Packager', 'Get-ErrorText', 'Test-Packager') {
        $definition = (Get-Command -Name $name -CommandType Function).Definition
        $iss.Commands.Add((New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($name, $definition)))
    }
    foreach ($name in 'TimeoutSec', 'PowerShellExe', 'ErrorActionPreference', 'ProgressPreference') {
        $iss.Variables.Add((New-Object System.Management.Automation.Runspaces.SessionStateVariableEntry($name, (Get-Variable -Name $name -ValueOnly), $null)))
    }
    $pool = [runspacefactory]::CreateRunspacePool(1, [math]::Max(1, $ThrottleLimit), $iss, $Host)
    $pool.Open()

    foreach ($script in $scripts) {
        $ps = [powershell]::Create()
        $ps.RunspacePool = $pool
        $null = $ps.AddCommand('Test-Packager').AddParameters(@{
            Script = $script; BootstrapPath = $bootstrapPath; WorkRoot = $workRoot
            KnownLinks = @($knownLinks | Where-Object Script -eq $script.Name)
        })
        $jobs.Add([pscustomobject]@{ Script = $script; PowerShell = $ps; Handle = $ps.BeginInvoke() })
    }

    $done = 0
    while ($jobs.Count) {
        $finished = @($jobs | Where-Object { $_.Handle.IsCompleted })
        if (-not $finished) { Start-Sleep -Milliseconds 250; continue }
        foreach ($job in $finished) {
            $null = $jobs.Remove($job)
            $done++
            try { $result = @($job.PowerShell.EndInvoke($job.Handle)) }
            catch {
                $result = @([pscustomobject]@{
                    Product = $null; Version = $null; DownloadUrl = $null; Result = 'Fail'; HttpStatus = $null
                    Script = $job.Script.Name; DurationSec = $null; Error = "Test harness failed: $($_.Exception.Message)"
                })
            }
            finally { $job.PowerShell.Dispose() }
            if (-not $result) {
                $result = @([pscustomobject]@{
                    Product = $null; Version = $null; DownloadUrl = $null; Result = 'Fail'; HttpStatus = $null
                    Script = $job.Script.Name; DurationSec = $null; Error = 'Test harness returned no result'
                })
            }
            foreach ($r in $result) { $rows.Add($r) }
            # rewrite the whole file (sorted, stable order): partial results survive an interrupted run
            ConvertTo-Json -InputObject @($rows | Sort-Object Script, Product, Version) -Depth 3 | Set-Content -LiteralPath $OutputPath -Encoding UTF8

            $results = @($result.Result)
            $color = if ($results -contains 'Fail') { 'Red' } elseif ($results -contains 'Warn') { 'Yellow' } else { 'Green' }
            $cachedNote = if (@($result | Where-Object { $_.Cached })) { ', cached' } else { '' }
            Write-Host ("[{0}/{1}] {2} -> {3} ({4:N0}s{5})" -f $done, $scripts.Count, $job.Script.Name, ($results -join ','), (@($result.DurationSec) | Select-Object -First 1), $cachedNote) -ForegroundColor $color
        }
    }
}
finally {
    # interrupted run: stop the remaining runspaces (their child processes end with their timeout / taskkill)
    foreach ($job in $jobs) { try { $job.PowerShell.Stop(); $job.PowerShell.Dispose() } catch { } }
    if ($pool) { $pool.Close(); $pool.Dispose() }
    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction Ignore
}

Write-Host ''
$rows | Group-Object Result | Sort-Object Name | ForEach-Object { Write-Host ("{0,-5} {1}" -f $_.Name, $_.Count) }
$rows | Where-Object Result -ne 'OK' | Format-Table Script, Result, Error -AutoSize -Wrap | Out-String -Width 220 | Write-Host
Write-Host "Report: $OutputPath"

if ($rows | Where-Object Result -eq 'Fail') { exit 1 } else { exit 0 }
#endregion main
