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
#>

[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot '..\packagers'),
    [string[]]$Include = @('New-*.ps1', 'Test-*Package.ps1'),
    [string[]]$Exclude = @('New-Microsoft365*', 'New-Microsoft65*'),
    [string]$OutputPath = (Join-Path (Get-Location) ("ConnectionTest-{0:yyyyMMdd-HHmm}.json" -f (Get-Date))),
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
param([string]$ScriptPath, [string]$ResultFile, [string]$Target)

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

function global:Register-PctDownload {
    param([string]$Uri)
    $uri = $Uri
    $global:__pctOutFileUris.Add($uri)
    if ($global:__pctPassThrough) {
        [pscustomobject]@{ Type = 'download'; Target = $global:__pctTarget; Uri = $uri; UserAgent = $global:__pctUserAgent } |
            ConvertTo-Json -Compress | Out-File -FilePath $global:__pctResultFile -Append -Encoding utf8
        throw 'PKGTEST_STOP: download intercepted'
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
        Register-PctDownload -Uri "https://www.powershellgallery.com/api/v2/package/$n/$v"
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

    $result = [ordered]@{ HttpStatus = $null; FinalUrl = $Url; ContentType = $null; ContentLength = $null; Error = $null }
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
    param([System.IO.FileInfo]$Script, [string]$BootstrapPath, [string]$WorkRoot, [string]$Target)

    $tempDir = Join-Path $WorkRoot ([guid]::NewGuid().Guid)
    $null = New-Item -Path $tempDir -ItemType Directory -Force
    $resultFile = Join-Path $WorkRoot "$([guid]::NewGuid().Guid).json"

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $PowerShellExe
    $psi.Arguments = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -ScriptPath "{1}" -ResultFile "{2}"' -f $BootstrapPath, $Script.FullName, $resultFile
    if ($Target) { $psi.Arguments += ' -Target "{0}"' -f $Target }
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

$rows = New-Object System.Collections.Generic.List[object]
$i = 0
try {
    foreach ($script in $scripts) {
        $i++
        Write-Host ("[{0}/{1}] {2}" -f $i, $scripts.Count, $script.Name) -NoNewline
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try { $run = Invoke-Packager -Script $script -BootstrapPath $bootstrapPath -WorkRoot $workRoot }
        catch { $run = [pscustomobject]@{ ExitCode = $null; StdOut = ''; StdErr = "PACKAGER ERROR: Test harness failed: $($_.Exception.Message)"; Calls = @(); TimedOut = $false } }

        # Get-Software is called twice per version (AutoPackaged + manual): one row per product version
        $calls = @($run.Calls | Group-Object { "$($_.Product)|$($_.productVersion)|$($_.downloadUrl)|$($_.DownloadLink)" } |
            ForEach-Object { $_.Group | Sort-Object { $_.LibraryVersion.Length } | Select-Object -First 1 })
        if (-not $calls) { $calls = @($null) }

        foreach ($call in $calls) {
            $row = [ordered]@{
                Product = $null; Version = $null; DownloadUrl = $null; Result = 'Fail'; HttpStatus = $null
                Vendor = $null; LibraryVersion = $null; ResolvedUrl = $null; ContentType = $null; ContentLength = $null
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
                if ($row.Version -notmatch '^\d+(\.\d+)+$') { $problems += "Unexpected version '$($row.Version)'" }

                $link = if ($source) { Get-LinkVerdict -Url $source -UserAgent $call.UserAgent }
                if (-not $link -or $link.Verdict -ne 'OK') {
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
                }
                if ($row.Result -eq 'OK' -and $problems) { $row.Result = 'Warn' }
                if ($problems) { $row.Error = $problems -join '; ' }
            }
            $row.DurationSec = [math]::Round($sw.Elapsed.TotalSeconds, 1)
            $obj = [pscustomobject]$row
            $rows.Add($obj)
            # rewrite the whole file: partial results survive an interrupted run
            ConvertTo-Json -InputObject $rows.ToArray() -Depth 3 | Set-Content -LiteralPath $OutputPath -Encoding UTF8
        }

        $results = ($rows | Where-Object Script -eq $script.Name).Result
        $color = if ($results -contains 'Fail') { 'Red' } elseif ($results -contains 'Warn') { 'Yellow' } else { 'Green' }
        Write-Host (" -> {0} ({1:N0}s)" -f ($results -join ','), $sw.Elapsed.TotalSeconds) -ForegroundColor $color
    }
}
finally {
    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction Ignore
}

Write-Host ''
$rows | Group-Object Result | Sort-Object Name | ForEach-Object { Write-Host ("{0,-5} {1}" -f $_.Name, $_.Count) }
$rows | Where-Object Result -ne 'OK' | Format-Table Script, Result, Error -AutoSize -Wrap | Out-String -Width 220 | Write-Host
Write-Host "Report: $OutputPath"

if ($rows | Where-Object Result -eq 'Fail') { exit 1 } else { exit 0 }
#endregion main
