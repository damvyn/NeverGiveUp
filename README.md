# NeverGiveUp

Version checker for the software packagers (`New-*Package.ps1`, `Test-*Package.ps1` in the private
packager repo).

Every 3 hours during the day on weekdays an external scheduler starts a GitHub Actions run (Windows runner) that executes each packager with the package-library cmdlets mocked:
version detection runs for real, nothing is uploaded, no install script is created. It then checks the
download link (HEAD / 1-byte GET, nothing is saved).

| Event | What you get |
|---|---|
| New product version | Issue **`new-version`**: *New version: Git 2.57.0*. Product, packaged → latest version, download link, packager name. If an even newer version appears while the issue is open, the same issue is updated. |
| Packager fails 2 runs in a row | Issue **`broken`**: *Broken: New-XPackage.ps1* with the error. Closes automatically when the packager works again. |

GitHub emails you about new issues when you watch the repo (**Watch → All activity**).

## Daily use

1. You get a `new-version` issue.
2. Run the packager in the build system as usual.
3. **Close the issue.** The next run records that version as packaged, dated when you closed it.
   Close it as **not planned** to skip a version: it is recorded the same way and you won't be
   asked about it again.

A `broken` issue that you close yourself stays muted until the packager works again.

**Removing or renaming a packager** in the packager repo: the next full run closes its open issues
(*not planned*, comment "removed from the packager repo") and deletes it from the state. A renamed
packager starts with a new baseline. As a safety net, nothing is removed when fewer than half of the
known packagers are in the results (e.g. a broken checkout).

## How it works

| File | Purpose |
|---|---|
| `scripts/Invoke-PackageConnectionTest.ps1` | Runs every packager in a child `powershell.exe` with mocked package-library cmdlets (aliases), a private TEMP folder (removed afterwards), and an `Invoke-WebRequest` / `Save-Module` hook. `-ThrottleLimit` packagers run at the same time (default 4). Writes `results.json` (sorted by script): Product, Version, DownloadUrl, Result, HttpStatus, ... Also works on its own on a test machine. |
| `scripts/Update-VersionState.ps1` | Compares `results.json` with `state/versions.json`, applies confirmations (closed issues), and opens, updates or closes issues. Writes the run summary. |
| `state/versions.json` | Per product track: `packaged`, `latest`, link (plus file headers for big downloads, see above), open issue. Per packager: health. The first run is the baseline: everything found counts as packaged. |
| `.github/workflows/version-check.yml` | The check itself. Started through `workflow_dispatch` by the external scheduler (see below) or manually. |

A packager that reports several versions (e.g. Desktop Runtime 8/9/10) gets one track per version line.

**Big downloads before the version is known** (e.g. Navisworks Freedom: 1.35 GB, version only in
`setup.xml` inside the media): the first run downloads as usual and stores the link with its
`Content-Length`, `ETag` and `Last-Modified` in `state/versions.json`. Later runs compare the link the
packager is about to download with the stored one; when the link is the same and a HEAD request still
reports the same headers, the download is skipped and the stored version is reported again
(`Cached = true` in `results.json`). A new link or any changed header means a normal download.
Microsoft 365 packagers are excluded (`-Exclude` default).

## Schedule

The workflow has no `schedule` trigger. Cron on a Linux server starts it through the `workflow_dispatch`
API, Mon–Fri at 04:00, 07:00, 10:00, 13:00 and 16:00 UTC (06:00–18:00 in UTC+2, one hour later in
summer time), no weekend runs. The Monday 04:00 run picks up everything released over the weekend.

```
00 4,7,10,13,16 * * 1-5 $HOME/ngu-dispatch.sh >> $HOME/ngu-dispatch.log 2>&1
```

The server's time zone is UTC. The script sends one request:

```
POST https://api.github.com/repos/damvyn/NeverGiveUp/actions/workflows/version-check.yml/dispatches
{"ref":"main"}
```

It uses a fine-grained personal access token limited to this repository with **Actions: Read and write**,
stored only on the server.

**Checks stop without any warning when the server is down or the token expires.** If there are no recent
runs under Actions, look at `~/ngu-dispatch.log` on the server and at the token's expiry date.

## Setup

1. **Deploy key**: lets this repo read the private packager repo.
   ```powershell
   # PowerShell 7: empty passphrase; check it with: ssh-keygen -y -P '' -f $env:TEMP\ngu_deploy
   ssh-keygen -t ed25519 -N '' -C NeverGiveUp -f $env:TEMP\ngu_deploy
   ```
   - Packager repo → Settings → Deploy keys → **Add deploy key**: paste `ngu_deploy.pub`,
     **leave "Allow write access" off**.
   - NeverGiveUp → Settings → Secrets and variables → Actions → **New repository secret**
     `PACKAGERS_DEPLOY_KEY` = contents of `ngu_deploy` (private key). Then delete both files.
2. **Repository secret** `PACKAGERS_REPO` = `owner/name` of the packager repo. It's a secret, not a
   variable, so the name is masked in the public run logs.
3. Optional **repository variable** (*Variables* tab):
   - `BROKEN_AFTER`: consecutive failed runs before a `broken` issue, default `2` (`1` = first failure)
4. Settings → Actions → General → Workflow permissions: **Read and write permissions**.
5. Actions → *Version check* → **Run workflow** (leave *include* empty). The first run creates
   `state/versions.json` (baseline) and opens no `new-version` issues.

The `new-version` and `broken` labels are created automatically.

## Run locally

About 30 packagers call `api.github.com`. Without a token the limit is 60 requests/hour per IP, so a
second full run within an hour fails them with HTTP 403. Set a token (any personal access token
without scopes is enough) to raise the limit to 5,000/hour:

```powershell
$env:GH_API_TOKEN = '<token>'
```

```powershell
# version + link report only (JSON), no state, no issues
.\scripts\Invoke-PackageConnectionTest.ps1 -Path C:\Packagers -OutputPath .\results.json

# same, skipping big downloads that did not change since the state was written
.\scripts\Invoke-PackageConnectionTest.ps1 -Path C:\Packagers -OutputPath .\results.json -StatePath .\state\versions.json

# preview what the checker would do with the issues
pwsh .\scripts\Update-VersionState.ps1 -ResultsPath .\results.json -StatePath $env:TEMP\versions.json -DryRun
```

A manual run with *include* filled in (e.g. `New-GitPackage.ps1`) only produces `results.json` (artifact).
It changes no state and no issues.

## Notes

- The repo is public: run logs, issues and `state/versions.json` are visible to anyone. They contain
  product names, versions, links and packager error messages, never the packager source code.
- Public repos: unlimited Actions minutes.
- Some vendors block cloud IP ranges. Such packagers show up as `broken` here even though they work
  in the build system.
