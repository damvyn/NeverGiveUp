<#
.SYNOPSIS
    Compares packager results with the stored state and opens/updates/closes GitHub issues.
.DESCRIPTION
    Input: JSON from Invoke-PackageConnectionTest.ps1. State: state/versions.json.

    products  (one entry per packager product track; a packager reporting several versions,
               e.g. Desktop Runtime 8/9/10, gets one track per major version)
      - first time seen        -> baseline: packaged = latest, no issue
      - latest <> packaged     -> issue 'new-version' (one per product, updated when a newer one appears)
      - issue closed by you    -> packaged = version of the issue (closed as 'not planned' = skipped)
      - latest back to packaged while the issue is open -> issue closed automatically

    scripts   (health of each packager)
      - Result Fail in -BrokenAfter consecutive runs -> issue 'broken'
      - packager works again   -> issue closed automatically
      - 'broken' issue closed by you while still failing -> muted until it works again

    removed   (packager known to the state but missing from the results)
      - open issues closed as 'not planned', state entries deleted
      - skipped when fewer than half of the known packagers are in the results (broken checkout)

    Writes a Markdown summary to $env:GITHUB_STEP_SUMMARY when present.
.PARAMETER ResultsPath
    JSON from Invoke-PackageConnectionTest.ps1.
.PARAMETER StatePath
    State file (created on first run).
.PARAMETER Repository
    owner/name of the repo that gets the issues. Default: $env:GITHUB_REPOSITORY.
.PARAMETER BrokenAfter
    Consecutive failed runs before a 'broken' issue is opened (1 = first failure).
.PARAMETER DryRun
    Do not call the GitHub API for changes; print what would be done.
.NOTES
    Requires PowerShell 7. Token: $env:GH_TOKEN (issues: write).
    AUTHOR:             damvyn
    HISTORY:
        [2026-12-10]    v.1.0   init
        [2026-12-11]    v.1.1   store contentLength / etag / lastModified for downloads made before the library check
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ResultsPath,
    [string]$StatePath = (Join-Path $PSScriptRoot '..\state\versions.json'),
    [string]$Repository = $env:GITHUB_REPOSITORY,
    [int]$BrokenAfter = 2,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$labelNew = 'new-version'
$labelBroken = 'broken'
$now = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')

if (-not $DryRun -and (-not $env:GH_TOKEN -or -not $Repository)) { throw 'GH_TOKEN and -Repository are required (or use -DryRun)' }


#region GitHub API
function Invoke-GitHub {
    param([string]$Method = 'GET', [string]$Path, $Body)

    if ($DryRun -and $Method -ne 'GET') {
        Write-Host "DRY-RUN $Method $Path $(if ($Body.title) { $Body.title })"
        return [pscustomobject]@{ number = 0; state = 'open'; html_url = '' }
    }
    if ($DryRun -and -not $env:GH_TOKEN) { return $null }

    $request = @{
        Method  = $Method
        Uri     = "https://api.github.com/repos/$Repository/$Path"
        Headers = @{
            Authorization          = "Bearer $env:GH_TOKEN"
            Accept                 = 'application/vnd.github+json'
            'X-GitHub-Api-Version' = '2022-11-28'
        }
    }
    if ($null -ne $Body) {
        $request.Body = $Body | ConvertTo-Json -Depth 5
        $request.ContentType = 'application/json; charset=utf-8'
    }
    Invoke-RestMethod @request
}

function Get-Issue {
    param([int]$Number)
    if (-not $Number) { return $null }
    try { Invoke-GitHub -Path "issues/$Number" }
    catch { Write-Warning "Cannot read issue #${Number}: $($_.Exception.Message)"; $null }
}

function New-Issue {
    param([string]$Title, [string]$Body, [string]$Label)
    $issue = Invoke-GitHub -Method POST -Path 'issues' -Body @{ title = $Title; body = $Body; labels = @($Label) }
    Write-Host "Opened issue #$($issue.number): $Title"
    $issue.number
}

function Close-Issue {
    param([int]$Number, [string]$Comment, [string]$Reason = 'completed')
    if (-not $Number) { return }
    if ($Comment) { $null = Invoke-GitHub -Method POST -Path "issues/$Number/comments" -Body @{ body = $Comment } }
    $null = Invoke-GitHub -Method PATCH -Path "issues/$Number" -Body @{ state = 'closed'; state_reason = $Reason }
    Write-Host "Closed issue #${Number}: $Comment"
}

function Initialize-Labels {
    $labels = @(
        @{ name = $labelNew; color = '0E8A16'; description = 'New product version: package it, then close the issue' }
        @{ name = $labelBroken; color = 'B60205'; description = 'Packager fails: version or download link not detected' }
    )
    foreach ($label in $labels) {
        try { $null = Invoke-GitHub -Path "labels/$($label.name)" }
        catch { $null = Invoke-GitHub -Method POST -Path 'labels' -Body $label }
    }
}
#endregion GitHub API


#region issue texts
function Get-NewVersionTitle { param($p) "New version: $($p.product) $($p.latest)" + $(if ($p.track) { " (track $($p.track))" }) }

function Get-NewVersionBody {
    param($p, [string]$Key)
@"
| | |
|---|---|
| **Product** | $($p.product) ($($p.vendor)) |
| **Packaged** | $($p.packaged) |
| **Latest** | **$($p.latest)** |
| **Download** | $($p.downloadUrl) |
| **Link check** | $($p.linkResult) $(if ($p.httpStatus) { "(HTTP $($p.httpStatus))" }) |
| **Packager** | ``$($p.script)`` |
| **Detected** | $($p.latestSince) |

Run ``$($p.script)`` in the build system, then **close this issue**: the checker records $($p.latest) as packaged.
Close it as **not planned** to skip this version.

<!-- ngu:new-version key="$Key" version="$($p.latest)" -->
"@
}

function Get-BrokenBody {
    param([string]$Script, $s)
@"
Packager ``$Script`` fails since $($s.failingSince) ($($s.failCount)+ consecutive runs).

``````
$($s.lastError)
``````

The issue closes automatically when the packager works again.
Closing it by hand mutes it until then.

<!-- ngu:broken script="$Script" -->
"@
}
#endregion issue texts


#region load state and results
if (Test-Path -LiteralPath $StatePath) {
    $state = Get-Content -LiteralPath $StatePath -Raw | ConvertFrom-Json -AsHashtable
} else {
    Write-Host "State file not found: first run, all detected versions become the baseline"
    $state = @{ schema = 1; created = $now }
}
if (-not $state.products) { $state.products = @{} }
if (-not $state.scripts) { $state.scripts = @{} }

$rows = @(Get-Content -LiteralPath $ResultsPath -Raw | ConvertFrom-Json)
if (-not $rows) { throw "No results in $ResultsPath" }
if (-not $DryRun) { Initialize-Labels }
#endregion load state and results


#region 1. confirmations: issues closed by the user since the last run
foreach ($key in @($state.products.Keys)) {
    $p = $state.products[$key]
    if (-not $p.issue) { continue }
    $issue = Get-Issue $p.issue
    if ($issue -and $issue.state -eq 'closed') {
        # When you closed it, not when this run noticed (up to a schedule interval later)
        $closedAt = if ($issue.closed_at -is [datetime]) { $issue.closed_at.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
                    elseif ($issue.closed_at) { ([datetimeoffset]$issue.closed_at).UtcDateTime.ToString('yyyy-MM-ddTHH:mm:ssZ') }
                    else { $now }
        $p.packaged = $p.issueVersion
        $p.packagedSince = $closedAt
        $p.lastConfirmation = @{ version = $p.issueVersion; issue = $p.issue; reason = $issue.state_reason; at = $closedAt }
        Write-Host "Confirmed: $key packaged = $($p.issueVersion) (issue #$($p.issue) $($issue.state_reason))"
        $p.issue = $null; $p.issueVersion = $null
    }
}
foreach ($name in @($state.scripts.Keys)) {
    $s = $state.scripts[$name]
    if (-not $s.brokenIssue) { continue }
    $issue = Get-Issue $s.brokenIssue
    if ($issue -and $issue.state -eq 'closed') {
        Write-Host "Broken issue #$($s.brokenIssue) for $name closed by user: muted until it works again"
        $s.brokenIssue = $null; $s.muted = $true
    }
}
#endregion


#region 2. products: versions
$newVersions = New-Object System.Collections.Generic.List[object]
foreach ($group in ($rows | Group-Object Script)) {
    $withVersion = @($group.Group | Where-Object { $_.Product -and $_.Version })
    # several versions from one packager (e.g. 8.x/9.x/10.x): track = shortest unique version prefix
    $tracks = @{}
    if ($withVersion.Count -gt 1) {
        for ($level = 1; $level -le 4; $level++) {
            foreach ($row in $withVersion) { $tracks[$row.Version] = (($row.Version -split '[.\-_ ]') | Select-Object -First $level) -join '.' }
            if (@($withVersion | ForEach-Object { "$($_.Product)|$($tracks[$_.Version])" } | Sort-Object -Unique).Count -eq $withVersion.Count) { break }
        }
    }
    foreach ($row in $withVersion) {
        $track = if ($tracks.Count) { $tracks[$row.Version] } else { '' }
        $key = (@($row.Script, $row.Product, $track) | Where-Object { $_ }) -join '|'

        $p = $state.products[$key]
        if (-not $p) {
            $p = @{ packaged = $row.Version; packagedSince = $now; firstSeen = $now; issue = $null; issueVersion = $null }
            $state.products[$key] = $p
            Write-Host "Baseline: $key = $($row.Version)"
        }
        if ($p.latest -ne $row.Version) { $p.latestSince = $now }
        $p.script = $row.Script; $p.product = $row.Product; $p.vendor = $row.Vendor; $p.track = $track
        $p.latest = $row.Version; $p.downloadUrl = $row.DownloadUrl; $p.linkResult = $row.Result
        $p.httpStatus = $row.HttpStatus
        # file headers of downloads made before the library check: next run skips the download when unchanged
        if (($row.Fetched -or $row.Cached) -and $row.ContentLength -and ($row.ETag -or $row.LastModified)) {
            $p.contentLength = $row.ContentLength; $p.etag = $row.ETag; $p.lastModified = $row.LastModified
        }
        else { foreach ($k in 'contentLength', 'etag', 'lastModified') { $p.Remove($k) } }

        if ($p.latest -ne $p.packaged) {
            $newVersions.Add($p)
            if (-not $p.issue) {
                $p.issue = New-Issue -Title (Get-NewVersionTitle $p) -Body (Get-NewVersionBody $p $key) -Label $labelNew
                $p.issueVersion = $p.latest
            }
            elseif ($p.issueVersion -ne $p.latest) {
                $null = Invoke-GitHub -Method PATCH -Path "issues/$($p.issue)" -Body @{ title = (Get-NewVersionTitle $p); body = (Get-NewVersionBody $p $key) }
                $null = Invoke-GitHub -Method POST -Path "issues/$($p.issue)/comments" -Body @{ body = "Newer version detected: **$($p.latest)** (was $($p.issueVersion))." }
                Write-Host "Updated issue #$($p.issue): $key $($p.issueVersion) -> $($p.latest)"
                $p.issueVersion = $p.latest
            }
        }
        elseif ($p.issue) {
            Close-Issue -Number $p.issue -Reason 'not_planned' -Comment "Vendor version is back to the packaged version $($p.packaged)."
            $p.issue = $null; $p.issueVersion = $null
        }
    }
}
#endregion


#region 3. scripts: health
$broken = New-Object System.Collections.Generic.List[object]
foreach ($group in ($rows | Group-Object Script)) {
    $name = $group.Name
    $s = $state.scripts[$name]
    if (-not $s) { $s = @{ failCount = 0; brokenIssue = $null; muted = $false }; $state.scripts[$name] = $s }
    $failed = @($group.Group | Where-Object Result -eq 'Fail')
    $s.lastResult = (@($group.Group.Result) | Sort-Object -Unique) -join ','

    if ($failed) {
        $errText = (@($failed | ForEach-Object {
            $what = (@($_.Product, $_.Version) | Where-Object { $_ }) -join ' '
            $msg = if ($_.Error.Length -gt 500) { $_.Error.Substring(0, 500) + ' ...' } else { $_.Error }
            if ($what) { "${what}: $msg" } else { $msg }
        }) | Select-Object -Unique) -join "`n"
        if (-not $s.failCount) { $s.failingSince = $now }
        # stop counting once an issue is due: the state file changes only when something really changes
        $s.failCount = [math]::Min([int]$s.failCount + 1, $BrokenAfter)
        $errorChanged = $s.lastError -ne $errText
        $s.lastError = $errText
        $broken.Add([pscustomobject]@{ Script = $name; Runs = $s.failCount; Error = $errText })

        if ($s.brokenIssue -and $errorChanged) {
            $null = Invoke-GitHub -Method PATCH -Path "issues/$($s.brokenIssue)" -Body @{ body = (Get-BrokenBody $name $s) }
            $null = Invoke-GitHub -Method POST -Path "issues/$($s.brokenIssue)/comments" -Body @{ body = "Error changed:`n``````n$errText`n``````" }
        }
        elseif (-not $s.brokenIssue -and -not $s.muted -and $s.failCount -ge $BrokenAfter) {
            $s.brokenIssue = New-Issue -Title "Broken: $name" -Body (Get-BrokenBody $name $s) -Label $labelBroken
        }
    }
    else {
        if (-not $s.failCount -and -not $s.brokenIssue -and -not $s.muted) { continue }
        if ($s.brokenIssue) {
            Close-Issue -Number $s.brokenIssue -Comment "Packager works again ($($s.lastResult))."
        }
        $s.failCount = 0; $s.failingSince = $null; $s.lastError = $null; $s.brokenIssue = $null; $s.muted = $false
    }
}
#endregion


#region 4. packagers removed from the repo
# Every packager that runs produces at least one row (even when it fails), so a packager known
# to the state but missing from the results was removed or renamed.
$removed = New-Object System.Collections.Generic.List[string]
$seen = @($rows.Script | Sort-Object -Unique)
$known = @(@($state.scripts.Keys) + @($state.products.Values | ForEach-Object { $_.script }) |
    Where-Object { $_ } | Sort-Object -Unique)
$gone = @($known | Where-Object { $seen -notcontains $_ })

# safety net: a broken checkout or a crashed run must not look like "everything was removed"
if ($gone.Count -and $seen.Count -lt [math]::Ceiling($known.Count / 2)) {
    Write-Warning "Only $($seen.Count) of $($known.Count) known packagers in the results: removal cleanup skipped"
    $gone = @()
}

foreach ($name in $gone) {
    $comment = "Packager ``$name`` was removed from the packager repo."
    foreach ($key in @($state.products.Keys | Where-Object { $state.products[$_].script -eq $name })) {
        $p = $state.products[$key]
        if ($p.issue) { Close-Issue -Number $p.issue -Reason 'not_planned' -Comment $comment }
        $state.products.Remove($key)
    }
    $s = $state.scripts[$name]
    if ($s -and $s.brokenIssue) { Close-Issue -Number $s.brokenIssue -Reason 'not_planned' -Comment $comment }
    $state.scripts.Remove($name)
    $removed.Add($name)
    Write-Host "Removed: $name (state entries deleted, open issues closed)"
}
#endregion


#region save state and summary
$sorted = [ordered]@{}
foreach ($k in ($state.Keys | Sort-Object)) {
    $v = $state[$k]
    if ($v -is [hashtable]) {
        $o = [ordered]@{}; foreach ($kk in ($v.Keys | Sort-Object)) { $o[$kk] = $v[$kk] }; $v = $o
    }
    $sorted[$k] = $v
}
$null = New-Item -Path (Split-Path $StatePath) -ItemType Directory -Force
$sorted | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $StatePath -Encoding utf8

$counts = $rows | Group-Object Result | ForEach-Object { "$($_.Name): $($_.Count)" }
$summary = @(
    "## Version check $now"
    ""
    "Packagers: $(@($rows.Script | Sort-Object -Unique).Count) · Rows: $($rows.Count) · $($counts -join ' · ')"
    ""
    "### New versions waiting for packaging ($($newVersions.Count))"
    if ($newVersions.Count) {
        "| Product | Packaged | Latest | Issue |"
        "|---|---|---|---|"
        $newVersions | ForEach-Object { "| $($_.product) $(if ($_.track) { "($($_.track))" }) | $($_.packaged) | **$($_.latest)** | #$($_.issue) |" }
    } else { "None." }
    ""
    "### Failing packagers ($($broken.Count))"
    if ($broken.Count) {
        "| Packager | Failed runs | Error |"
        "|---|---|---|"
        $broken | ForEach-Object { "| $($_.Script) | $($_.Runs) | $(($_.Error -replace '\r?\n', '<br>') -replace '\|', '\|') |" }
    } else { "None." }
    if ($removed.Count) {
        ""
        "### Packagers removed from the repo ($($removed.Count))"
        $removed | ForEach-Object { "- ``$_``" }
    }
) -join "`n"

Write-Host $summary
if ($env:GITHUB_STEP_SUMMARY) { $summary | Out-File -FilePath $env:GITHUB_STEP_SUMMARY -Append -Encoding utf8 }
#endregion
