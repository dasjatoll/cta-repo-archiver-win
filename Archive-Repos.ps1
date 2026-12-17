<#
Archive-Repos.ps1

MODES (-Mode): Test | Dry | Serious
EXIT: 0 ok | 1 problems | 2 lock held | 3 setup error

DEPENDENCIES: git, 7z, PowerShell 5.1+

READ ORDER: 00 header -> 10 pipeline -> 11 test -> 12 entry (embeds repo list)

CHANGES vs. previous version:
- 7z is now started with an explicit WorkingDirectory (Push-Location does not
  affect child processes started via ProcessStartInfo). This was the cause of
  "repo.git not found" in every snapshot.
- Same fix for the releases archive.
- Failed clones no longer leave a half-finished repo.git behind.
- $args no longer shadowed in Invoke-Releases.
- TLS 1.2 forced and progress bar disabled (PS 5.1 download speed).
- File is pure ASCII (HTML entities instead of umlauts) -> no encoding issues.
#>
[CmdletBinding()]
param(
    [ValidateSet('Test','Dry','Serious')][string]$Mode = 'Dry',
    [string]$Root        = "C:\RepoArchive",
    [switch]$AllowGitPrompt,
    [switch]$Quiet,
    [string]$GitHubToken = "",
    [int]$DelaySec       = 3,
    [int]$JitterSec      = 4,
    [int]$MinFreeGB      = 5,
    [int]$HourlyKeep     = 24,
    [int]$DailyKeep      = 14,
    [int]$WeeklyKeep     = 8,
    [int]$MonthlyKeep    = 6,
    [int]$MaxRetries     = 3,
    [int]$TimeoutSec     = 60,
    [int]$LowSpeedLimit  = 1000,
    [int]$LowSpeedTime   = 60,
    [string]$SevenZip    = "C:\Program Files\7-Zip\7z.exe",
    [string]$Git         = "git"
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

# ========================================================================
# SECTION 01 - TOOL CHECKS
# ========================================================================

if (-not (Get-Command $Git -ErrorAction SilentlyContinue)) {
    Write-Host "Setup error: git not found in PATH. Install git or pass -Git <path>." -ForegroundColor Red
    exit 3
}

# Resolve 7-Zip. If the user passed -SevenZip explicitly, honour it strictly
# (accept either the exe or the containing directory). Otherwise search PATH
# and common install locations.
function Find-SevenZip {
    param([string]$Explicit, [bool]$IsExplicit)

    if ($IsExplicit -and $Explicit) {
        if (Test-Path -LiteralPath $Explicit -PathType Leaf) {
            return $Explicit
        }
        if (Test-Path -LiteralPath $Explicit -PathType Container) {
            foreach ($exe in @("7z.exe","7za.exe","7zz.exe")) {
                $p = Join-Path $Explicit $exe
                if (Test-Path -LiteralPath $p -PathType Leaf) { return $p }
            }
        }
        return $null
    }

    foreach ($cand in @("7z","7za","7zz")) {
        $c = Get-Command $cand -ErrorAction SilentlyContinue
        if ($c) { return $c.Source }
    }
    foreach ($p in @(
        "C:\Program Files\7-Zip\7z.exe",
        "C:\Program Files (x86)\7-Zip\7z.exe",
        "C:\Program Files\7-Zip\7za.exe",
        "C:\Program Files (x86)\7-Zip\7za.exe",
        "C:\Program Files\7-Zip\7zz.exe",
        "C:\Program Files (x86)\7-Zip\7zz.exe",
        "C:\ProgramData\chocolatey\bin\7z.exe",
        "C:\ProgramData\chocolatey\lib\7zip\tools\7z.exe"
    )) {
        if (Test-Path -LiteralPath $p -PathType Leaf) { return $p }
    }
    return $null
}

$sevenZipPath = Find-SevenZip -Explicit $SevenZip -IsExplicit ($PSBoundParameters.ContainsKey('SevenZip'))
if (-not $sevenZipPath) {
    Write-Host "Setup error: 7z not found. Install 7-Zip or pass -SevenZip <path>." -ForegroundColor Red
    Write-Host "  Tip: -SevenZip accepts either 7z.exe or the folder that contains it." -ForegroundColor Yellow
    exit 3
}

# ========================================================================
# SECTION 02 - HELPERS
# ========================================================================

function Clean-Text {
    param([string]$s)
    if (-not $s) { return "" }
    $t = ($s -replace "[\r\n]+", ' ').Trim()
    if ($t.Length -gt 500) { $t = $t.Substring(0, 500) }
    return $t
}

function Escape-Html {
    param([string]$s)
    if ($null -eq $s) { return "" }
    return ($s -replace '&','&amp;' -replace '<','&lt;' -replace '>','&gt;' -replace '"','&quot;' -replace "'",'&#39;')
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ("{0:N2} GB" -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ("{0:N1} MB" -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ("{0:N1} KB" -f ($Bytes / 1KB)) }
    return "$Bytes B"
}

# ========================================================================
# SECTION 03 - URL PARSE
# ========================================================================

function Parse-RepoUrl {
    param([string]$Url)
    $u = $Url.Trim()

    if ($u -match '^file://') {
        $p = $u.Substring(7)
        if ($p -match '^localhost/') { $p = $p.Substring(10) }
        if ($p -match '^/[A-Za-z]:')  { $p = $p.Substring(1) }
        $p = ($p -replace '\\','/').TrimEnd('/')
        if ($p -match '\.git$') { $p = $p.Substring(0, $p.Length - 4) }
        if (-not $p) { throw "Empty file path in URL: $u" }
        $safe = ($p -replace '[:\\/]+', '_').Trim('_')
        if (-not $safe) { $safe = "repo" }
        if ($safe.Length -gt 80) { $safe = $safe.Substring(0, 80) }
        return [pscustomobject]@{ Host = 'local'; Path = $safe; Display = "local/$safe" }
    }
    if ($u -match '^[a-zA-Z][a-zA-Z0-9+.-]*://') {
        $uri = [System.Uri]$u
        $hostName = $uri.Host
        $path = ($uri.AbsolutePath.TrimStart('/') -replace '\.git$', '').TrimEnd('/')
        if (-not $hostName -or -not $path) { throw "Could not parse URL: $u" }
        return [pscustomobject]@{ Host = $hostName; Path = $path; Display = "$hostName/$path" }
    }
    if ($u -match '^[^@]+@([^:]+):(.+)$') {
        $hostName = $matches[1]
        $path = ($matches[2] -replace '\.git$', '').TrimEnd('/')
        return [pscustomobject]@{ Host = $hostName; Path = $path; Display = "$hostName/$path" }
    }
    throw "Unrecognized URL: $u"
}

# ========================================================================
# SECTION 04 - FINGERPRINT
# ========================================================================

function Get-RefsFingerprint {
    param([string]$MirrorDir)
    $head = "(none)"
    try {
        $h = & $Git -C $MirrorDir rev-parse HEAD 2>$null
        if ($LASTEXITCODE -eq 0 -and $h) { $head = ($h | Out-String).Trim() }
    } catch { }
    $refs = @()
    try {
        $r = & $Git -C $MirrorDir for-each-ref --format='%(objectname) %(refname)' 2>$null
        if ($r) { $refs = @($r | Sort-Object) }
    } catch { }
    $content = "HEAD $head`n" + ($refs -join "`n")
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($content)
    $sha = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
    return ([BitConverter]::ToString($sha) -replace '-', '').ToLower()
}

# ========================================================================
# SECTION 05 - GIT FETCH
# ========================================================================

function Invoke-GitFetch {
    param([string]$Url, [string]$MirrorDir, [string]$Display)
    $isClone = -not (Test-Path -LiteralPath $MirrorDir)
    $attempt = 0

    while ($true) {
        $attempt++
        $exit = 1
        $err  = ""
        try {
            $pinfo = New-Object System.Diagnostics.ProcessStartInfo
            $pinfo.FileName = $Git
            if ($isClone) {
                $parent = Split-Path -Parent $MirrorDir
                if (-not (Test-Path -LiteralPath $parent)) {
                    New-Item -ItemType Directory -Path $parent -Force | Out-Null
                }
                $pinfo.Arguments = 'clone --mirror --quiet "{0}" "{1}"' -f $Url, $MirrorDir
            } else {
                $pinfo.Arguments = '-C "{0}" -c http.lowSpeedLimit={1} -c http.lowSpeedTime={2} fetch --prune --prune-tags origin --quiet' -f `
                    $MirrorDir, $LowSpeedLimit, $LowSpeedTime
            }
            $pinfo.RedirectStandardError  = $true
            $pinfo.RedirectStandardOutput = $true
            $pinfo.UseShellExecute        = $false
            $pinfo.CreateNoWindow         = $true

            $proc = [System.Diagnostics.Process]::Start($pinfo)
            $err  = $proc.StandardError.ReadToEnd()
            [void]$proc.StandardOutput.ReadToEnd()
            $proc.WaitForExit()
            $exit = $proc.ExitCode
        } catch {
            $err  = $_.Exception.Message
            $exit = 1
        }

        if ($exit -eq 0) {
            return @{ Ok = $true; ErrorClass = $null; Message = $null }
        }

        # A failed clone can leave a half-finished directory behind; remove it
        # so the next run does a clean clone instead of a broken fetch.
        if ($isClone -and (Test-Path -LiteralPath $MirrorDir)) {
            Remove-Item -LiteralPath $MirrorDir -Recurse -Force -ErrorAction SilentlyContinue
        }

        $combined = (($err + ' ') -as [string]).ToLower()
        $class = 'Error'
        if     ($combined -match 'could not resolve|failed to connect|connection timed|network is unreachable|no route to host|operation too slow|timed out|timeout') { $class = 'Network'   }
        elseif ($combined -match '401|403|authentication failed|access denied|permission denied|requires authentication|invalid username')     { $class = 'Auth'      }
        elseif ($combined -match '\b451\b|dmca|takedown')                                                                                        { $class = 'DMCA'      }
        elseif ($combined -match '\b429\b|rate limit|too many requests')                                                                         { $class = 'RateLimit' }
        elseif ($combined -match '\b404\b|not found|does not appear to be a git repository|repository .* not found')                             { $class = '404'       }

        if ($class -in @('Network','RateLimit') -and $attempt -lt $MaxRetries) {
            $wait = [int]([Math]::Pow(2, $attempt) * 2) + (Get-Random -Minimum 0 -Maximum 5)
            Write-Status "WARN" $Display ("retry in {0}s ({1})" -f $wait, $class)
            Start-Sleep -Seconds $wait
            continue
        }

        return @{ Ok = $false; ErrorClass = $class; Message = (Clean-Text $err) }
    }
}

# ========================================================================
# SECTION 06 - 7z SNAPSHOT
# ========================================================================

function New-Snapshot {
    param([string]$MirrorDir, [string]$TargetPath)
    $tmpPath = "$TargetPath.part"
    if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
    $parent = Split-Path -Parent $MirrorDir
    $leaf   = Split-Path -Leaf   $MirrorDir

    try {
        $pinfo = New-Object System.Diagnostics.ProcessStartInfo
        $pinfo.FileName = $sevenZipPath
        # FIX: child processes do not inherit PowerShell's Push-Location.
        # Without this, 7z looked for "repo.git" in the script's directory.
        $pinfo.WorkingDirectory = $parent
        $pinfo.Arguments = 'a -t7z -m0=lzma2 -mx=9 -bso0 -bsp0 "{0}" "{1}"' -f $tmpPath, $leaf
        $pinfo.RedirectStandardError  = $true
        $pinfo.RedirectStandardOutput = $true
        $pinfo.UseShellExecute        = $false
        $pinfo.CreateNoWindow         = $true
        $proc = [System.Diagnostics.Process]::Start($pinfo)
        $err  = $proc.StandardError.ReadToEnd()
        [void]$proc.StandardOutput.ReadToEnd()
        $proc.WaitForExit()
        if ($proc.ExitCode -ne 0) {
            Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue
            return @{ Ok = $false; Message = (Clean-Text "7z exit $($proc.ExitCode): $err") }
        }
        Move-Item -LiteralPath $tmpPath -Destination $TargetPath -Force
        return @{ Ok = $true; Message = $null }
    } catch {
        Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue
        return @{ Ok = $false; Message = (Clean-Text $_.Exception.Message) }
    }
}

# ========================================================================
# SECTION 07 - RETENTION
# ========================================================================

function Invoke-Retention {
    param([string]$RepoDir, [string]$HistoryFile, [int]$H, [int]$D, [int]$W, [int]$M)
    if (-not (Test-Path -LiteralPath $HistoryFile)) { return 0 }
    $rows = @()
    try { $rows = @(Import-Csv -LiteralPath $HistoryFile -ErrorAction SilentlyContinue) } catch { $rows = @() }
    if ($rows.Count -le 1) { return 0 }

    $nowD = Get-Date
    $sorted = $rows | Sort-Object { [datetime]::ParseExact($_.timestamp, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) } -Descending

    $hourCutoff = $nowD.AddHours(-24)
    $dayCutoff  = $nowD.AddDays(-14)
    $weekCutoff = $nowD.AddDays(-56)
    $epoch      = [datetime]'2024-01-01'

    $kept = @{}
    $hourKeys  = @{}; $dayKeys   = @{}; $weekKeys = @{}; $monthKeys = @{}

    foreach ($row in $sorted) {
        $ts = [datetime]::ParseExact($row.timestamp, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
        $key = $null; $keys = $null; $limit = 0
        if     ($ts -ge $hourCutoff) { $key = $ts.ToString('yyyy-MM-dd-HH'); $keys = $hourKeys;  $limit = $H }
        elseif ($ts -ge $dayCutoff)  { $key = $ts.ToString('yyyy-MM-dd');    $keys = $dayKeys;   $limit = $D }
        elseif ($ts -ge $weekCutoff) { $key = 'w' + [int][Math]::Floor(($ts - $epoch).TotalDays / 7); $keys = $weekKeys; $limit = $W }
        else                         { $key = $ts.ToString('yyyy-MM');       $keys = $monthKeys; $limit = $M }

        if ($keys.ContainsKey($key)) { continue }
        if ($keys.Count -ge $limit)  { continue }
        $keys[$key] = $true
        $kept[$row.snapshot_file] = $true
    }

    $deleted = 0
    $newRows = @()
    foreach ($row in $rows) {
        if ($kept.ContainsKey($row.snapshot_file)) {
            $newRows += $row
        } else {
            $full = Join-Path $RepoDir $row.snapshot_file
            if (Test-Path -LiteralPath $full) {
                Remove-Item -LiteralPath $full -Force -ErrorAction SilentlyContinue
                $deleted++
            }
        }
    }
    if ($deleted -gt 0) {
        if ($newRows.Count -gt 0) { $newRows | Export-Csv -LiteralPath $HistoryFile -NoTypeInformation -Encoding UTF8 }
        else                     { Remove-Item -LiteralPath $HistoryFile -Force -ErrorAction SilentlyContinue }
    }
    return $deleted
}

# ========================================================================
# SECTION 08 - RELEASES (GitHub only)
# ========================================================================

function Invoke-Releases {
    param([string]$Path, [string]$RepoDir, [string]$Display)
    $parts = $Path -split '/', 2
    if ($parts.Count -lt 2) { return }
    $owner = $parts[0]
    $repoName = ($parts[1] -split '/')[0]
    $headers = @{ 'User-Agent' = 'RepoArchiver/1.0'; 'Accept' = 'application/vnd.github+json' }
    if ($GitHubToken) { $headers['Authorization'] = "Bearer $GitHubToken" }

    try {
        $releases = Invoke-RestMethod -Uri "https://api.github.com/repos/$owner/$repoName/releases?per_page=100" -Headers $headers -TimeoutSec 30 -ErrorAction Stop
    } catch {
        Write-Status "WARN" $Display ("releases API: {0}" -f (Clean-Text $_.Exception.Message))
        Add-Problem $Display "WARN" ("releases API failed: " + (Clean-Text $_.Exception.Message))
        return
    }
    if (-not $releases) { return }

    $relDir = Join-Path $RepoDir "releases"
    if (-not (Test-Path -LiteralPath $relDir)) { New-Item -ItemType Directory -Path $relDir -Force | Out-Null }

    $newAssets = 0
    foreach ($rel in $releases) {
        $tag = ($rel.tag_name -replace '[^\w\.\-]', '_')
        $sub = Join-Path $relDir $tag
        foreach ($asset in $rel.assets) {
            $aname = ($asset.name -replace '[^\w\.\-]', '_')
            $afile = Join-Path $sub $aname
            if (-not (Test-Path -LiteralPath $afile)) {
                if (-not (Test-Path -LiteralPath $sub)) { New-Item -ItemType Directory -Path $sub -Force | Out-Null }
                try {
                    Invoke-WebRequest -Uri $asset.browser_download_url -OutFile $afile -Headers $headers -TimeoutSec 300 -ErrorAction Stop
                    $newAssets++
                } catch {
                    Remove-Item -LiteralPath $afile -Force -ErrorAction SilentlyContinue
                    Write-Status "WARN" $Display ("asset: {0}" -f (Clean-Text $_.Exception.Message))
                }
            }
        }
    }

    if ($newAssets -gt 0) {
        $relArchive = Join-Path $RepoDir "releases.7z"
        try {
            $zArgs = if (Test-Path -LiteralPath $relArchive) {
                @('u', $relArchive, '*', '-bso0', '-bsp0')
            } else {
                @('a', '-t7z', '-m0=lzma2', '-mx=9', $relArchive, '*', '-bso0', '-bsp0')
            }
            $pinfo = New-Object System.Diagnostics.ProcessStartInfo
            $pinfo.FileName = $sevenZipPath
            # FIX: explicit working dir so '*' resolves inside the releases folder.
            $pinfo.WorkingDirectory = $relDir
            $pinfo.Arguments = (($zArgs | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -join ' ')
            $pinfo.UseShellExecute        = $false
            $pinfo.CreateNoWindow         = $true
            $pinfo.RedirectStandardError  = $true
            $pinfo.RedirectStandardOutput = $true
            $proc = [System.Diagnostics.Process]::Start($pinfo)
            $zErr = $proc.StandardError.ReadToEnd()
            [void]$proc.StandardOutput.ReadToEnd()
            $proc.WaitForExit()
            if ($proc.ExitCode -ne 0) {
                Write-Status "WARN" $Display ("releases 7z exit {0}" -f $proc.ExitCode)
                Add-Problem $Display "WARN" ("releases 7z exit $($proc.ExitCode): " + (Clean-Text $zErr))
            }
        } catch {
            Write-Status "WARN" $Display ("releases 7z: {0}" -f (Clean-Text $_.Exception.Message))
            Add-Problem $Display "WARN" ("releases 7z failed: " + (Clean-Text $_.Exception.Message))
        }
    }
}

# ========================================================================
# SECTION 09 - LOGGING
# ========================================================================

function Write-Status {
    param([string]$Level, [string]$Repo, [string]$Detail)
    $ts = Get-Date -Format 'HH:mm:ss'
    $line = "[{0}] {1,-4} {2,-42} {3}" -f $ts, $Level, $Repo, $Detail
    $color = switch ($Level) {
        'OK'    { 'Green'    }
        'SKIP'  { 'DarkGray' }
        'WARN'  { 'Yellow'   }
        'FEHL'  { 'Red'      }
        default { 'Gray'     }
    }
    $show = (-not $script:Quiet) -or ($Level -in @('WARN','FEHL'))
    if ($show) { Write-Host $line -ForegroundColor $color }
    try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 } catch { }
}

function Write-LiveProgress {
    param([int]$Index, [int]$Total, [string]$Repo, [string]$Phase)
    if (-not $script:ShowLiveProgress) { return }
    $line = "[{0}/{1}] {2,-42} {3}" -f $Index, $Total, $Repo, $Phase
    if ($line.Length -gt 118) { $line = $line.Substring(0, 118) }
    Write-Host ("`r" + $line.PadRight(119)) -NoNewline
}

function Clear-LiveProgress {
    if (-not $script:ShowLiveProgress) { return }
    Write-Host ("`r" + (' ' * 119) + "`r") -NoNewline
}

function Add-Problem {
    param([string]$Repo, [string]$Class, [string]$Message)
    $rec = [pscustomobject]@{
        timestamp   = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        run_id      = $script:RunId
        repo        = $Repo
        error_class = $Class
        message     = (Clean-Text $Message)
    }
    [void]$script:ProblemsThisRun.Add($rec)
    $script:HadProblem = $true
    $rec | Export-Csv -LiteralPath $script:ProblemsFile -Append -NoTypeInformation -Encoding UTF8
}

function Add-StatusRow {
    param(
        [string]$Repo, [string]$Status, [long]$DurationMs,
        [string]$SnapshotFile = "", [long]$SnapshotSize = 0,
        [string]$ErrorClass = "", [string]$ErrorMessage = ""
    )
    $rec = [pscustomobject]@{
        timestamp           = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        run_id              = $script:RunId
        repo                = $Repo
        status              = $Status
        duration_ms         = $DurationMs
        snapshot_file       = $SnapshotFile
        snapshot_size_bytes = $SnapshotSize
        error_class         = $ErrorClass
        error_message       = (Clean-Text $ErrorMessage)
    }
    $rec | Export-Csv -LiteralPath $script:StatusFile -Append -NoTypeInformation -Encoding UTF8
}

# ========================================================================
# SECTION 10 - PIPELINE
# ========================================================================

function Invoke-ArchivePipeline {
    param(
        [string]$Root,
        [bool]$DryRun,
        [bool]$IncludeReleases,
        [string]$RunId
    )

    $script:RunId       = $RunId
    $script:Quiet       = $Quiet
    $script:ProblemsThisRun = New-Object System.Collections.ArrayList
    $script:HadProblem  = $false
    $script:ShowLiveProgress = (-not [Console]::IsOutputRedirected) -and (-not $Quiet) -and (-not $DryRun)

    $logsDir = Join-Path $Root "logs"
    if (-not (Test-Path -LiteralPath $logsDir)) { New-Item -ItemType Directory -Path $logsDir -Force | Out-Null }
    $script:LogFile = Join-Path $logsDir "run-$RunId.log"

    $month = (Get-Date).ToString('yyyy-MM')
    $script:StatusFile   = Join-Path $Root "status-$month.csv"
    $script:ProblemsFile = Join-Path $Root "problems-$month.csv"

    $reposFile = Join-Path $Root "repos.txt"
    if (-not (Test-Path -LiteralPath $reposFile)) {
        return @{ OkCount=0; SkipCount=0; WarnCount=0; FehlCount=0; Problems=$script:ProblemsThisRun
                  Error="repos.txt missing at $reposFile"; ErrorType="FileNotFound"; ErrorLine=0; ErrorStack="" }
    }
    $repos = @()
    $lineNo = 0
    Get-Content -LiteralPath $reposFile | ForEach-Object {
        $lineNo++
        $line = $_.Trim()
        if (-not $line -or $line.StartsWith('#')) { return }
        $parts = $line -split '\s*\|\s*'
        $url = $parts[0].Trim()
        $ret = $null
        if ($parts.Count -gt 1 -and $parts[1]) {
            $nums = @($parts[1].Split(',') | ForEach-Object { [int]$_.Trim() })
            if ($nums.Count -ne 4) { throw "repos.txt line $lineNo - retention must have 4 numbers (h,d,w,m)" }
            $ret = $nums
        }
        $repos += [pscustomobject]@{ Url = $url; Retention = $ret; LineNo = $lineNo }
    }
    if ($repos.Count -eq 0) {
        return @{ OkCount=0; SkipCount=0; WarnCount=0; FehlCount=0; Problems=$script:ProblemsThisRun
                  Error="no repositories in $reposFile"; ErrorType="EmptyConfig"; ErrorLine=0; ErrorStack="" }
    }

    $banner = "Repo Archiver  |  mode: $Mode  |  root: $Root  |  repos: $($repos.Count)  |  run: $RunId"
    Write-Host $banner -ForegroundColor Cyan
    if ($DryRun) { Write-Host "*** DRY RUN: fetch only, no snapshots, no gc, no deletion ***" -ForegroundColor Yellow }
    Add-Content -LiteralPath $script:LogFile -Value "=== $banner | dry=$DryRun ===" -Encoding UTF8

    $okCount = 0; $skipCount = 0; $warnCount = 0; $fehlCount = 0
    $total = $repos.Count
    $idx = 0

    try {

    foreach ($repo in $repos) {
        $idx++
        $sw = [System.Diagnostics.Stopwatch]::StartNew()

        $parsed = $null
        try { $parsed = Parse-RepoUrl $repo.Url }
        catch {
            Clear-LiveProgress
            Write-Status "FEHL" $repo.Url ("bad URL: " + (Clean-Text $_.Exception.Message))
            Add-Problem $repo.Url "Error" ("bad URL: " + (Clean-Text $_.Exception.Message))
            Add-StatusRow $repo.Url "FEHL" $sw.ElapsedMilliseconds
            $fehlCount++
            continue
        }
        $display = $parsed.Display

        $pathWin     = $parsed.Path -replace '/', '\'
        $repoDir     = Join-Path $Root (Join-Path "snapshots" (Join-Path $parsed.Host $pathWin))
        $mirrorDir   = Join-Path $repoDir "repo.git"
        $historyFile = Join-Path $repoDir "history.csv"

        if (-not (Test-Path -LiteralPath $repoDir)) { New-Item -ItemType Directory -Path $repoDir -Force | Out-Null }

        Write-LiveProgress $idx $total $display "fetching"

        $fetch = Invoke-GitFetch -Url $repo.Url -MirrorDir $mirrorDir -Display $display
        if (-not $fetch.Ok) {
            Clear-LiveProgress
            $cls = $fetch.ErrorClass
            $hint = switch ($cls) {
                '404'       { 'not found / deleted / renamed / private' }
                'DMCA'      { 'takedown or HTTP 451' }
                'Auth'      { 'auth failed - check credential helper' }
                'Network'   { 'network error' }
                'RateLimit' { 'rate limited' }
                default     { 'git error' }
            }
            Write-Status "FEHL" $display ("{0} - {1}" -f $cls, $hint)
            Add-Problem $display $cls $fetch.Message
            Add-StatusRow $display "FEHL" $sw.ElapsedMilliseconds "" 0 $cls $fetch.Message
            $fehlCount++
            if ($idx -lt $total) { Start-Sleep -Seconds ($DelaySec + (Get-Random -Minimum 0 -Maximum ($JitterSec + 1))) }
            continue
        }

        $hasSubmodules = $false
        try {
            & $Git -C $mirrorDir cat-file -e HEAD:.gitmodules 2>$null | Out-Null
            if ($LASTEXITCODE -eq 0) { $hasSubmodules = $true }
        } catch { }
        if ($hasSubmodules) {
            Write-Status "WARN" $display "submodules present (not archived)"
            Add-Problem $display "WARN" "repo contains .gitmodules - submodules were NOT archived"
            $warnCount++
        }

        $fp = Get-RefsFingerprint $mirrorDir

        $lastFp = $null
        if (Test-Path -LiteralPath $historyFile) {
            try {
                $rows = @(Import-Csv -LiteralPath $historyFile -ErrorAction SilentlyContinue)
                if ($rows.Count -gt 0) {
                    $last = $rows | Sort-Object { [datetime]::ParseExact($_.timestamp, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) } | Select-Object -Last 1
                    $lastFp = $last.refs_sha
                }
            } catch { }
        }

        $h,$d,$w,$m = if ($repo.Retention) { $repo.Retention } else { @($HourlyKeep,$DailyKeep,$WeeklyKeep,$MonthlyKeep) }

        if ($fp -eq $lastFp) {
            $deleted = 0
            if (-not $DryRun) {
                $deleted = Invoke-Retention -RepoDir $repoDir -HistoryFile $historyFile -H $h -D $d -W $w -M $m
            }
            Clear-LiveProgress
            $detail = if ($deleted -gt 0) { "unchanged (retention: -$deleted)" } else { "unchanged" }
            Write-Status "SKIP" $display $detail
            Add-StatusRow $display "SKIP" $sw.ElapsedMilliseconds
            $skipCount++
            if ($idx -lt $total) { Start-Sleep -Seconds ($DelaySec + (Get-Random -Minimum 0 -Maximum ($JitterSec + 1))) }
            continue
        }

        if ($DryRun) {
            Clear-LiveProgress
            Write-Status "WARN" $display "would snapshot (dry run)"
            Add-StatusRow $display "SKIP" $sw.ElapsedMilliseconds
            $skipCount++
            if ($idx -lt $total) { Start-Sleep -Seconds 1 }
            continue
        }

        $dFree = $null
        try {
            $drv = (Get-Item -LiteralPath $Root).PSDrive
            if ($drv -and $null -ne $drv.Free) { $dFree = [Math]::Round($drv.Free / 1GB, 2) }
        } catch { }
        if ($null -ne $dFree -and $dFree -lt $MinFreeGB) {
            Clear-LiveProgress
            Write-Status "WARN" $display ("low space: {0} GB free < {1} GB - snapshot skipped" -f $dFree, $MinFreeGB)
            Add-Problem $display "WARN" ("snapshot skipped: only $dFree GB free (min $MinFreeGB)")
            Add-StatusRow $display "WARN" $sw.ElapsedMilliseconds "" 0 "Space" "free=$dFree GB"
            $warnCount++
            if ($idx -lt $total) { Start-Sleep -Seconds ($DelaySec + (Get-Random -Minimum 0 -Maximum ($JitterSec + 1))) }
            continue
        }

        Write-LiveProgress $idx $total $display "packing"

        $snapTime = Get-Date
        $snapName = "snap-$($snapTime.ToString('yyyyMMdd-HHmmss')).7z"
        $snapPath = Join-Path $repoDir $snapName
        $counter = 1
        while (Test-Path -LiteralPath $snapPath) {
            $snapName = "snap-$($snapTime.ToString('yyyyMMdd-HHmmss'))-$counter.7z"
            $snapPath = Join-Path $repoDir $snapName
            $counter++
        }

        $snap = New-Snapshot -MirrorDir $mirrorDir -TargetPath $snapPath
        if (-not $snap.Ok) {
            Clear-LiveProgress
            Write-Status "FEHL" $display ("snapshot failed: " + $snap.Message)
            Add-Problem $display "Error" ("7z: " + $snap.Message)
            Add-StatusRow $display "FEHL" $sw.ElapsedMilliseconds "" 0 "Error" $snap.Message
            $fehlCount++
            if ($idx -lt $total) { Start-Sleep -Seconds ($DelaySec + (Get-Random -Minimum 0 -Maximum ($JitterSec + 1))) }
            continue
        }

        $snapSize = (Get-Item -LiteralPath $snapPath).Length

        Write-LiveProgress $idx $total $display "gc"
        $gcSw = [System.Diagnostics.Stopwatch]::StartNew()
        try { & $Git -C $mirrorDir gc --prune=now --quiet 2>$null | Out-Null } catch { }
        $gcSw.Stop()
        $gcSec = [int][Math]::Round($gcSw.Elapsed.TotalSeconds)

        $headSha = ""
        try {
            $h2 = & $Git -C $mirrorDir rev-parse HEAD 2>$null
            if ($LASTEXITCODE -eq 0 -and $h2) { $headSha = ($h2 | Out-String).Trim() }
        } catch { }

        $histRow = [pscustomobject]@{
            timestamp     = $snapTime.ToString('yyyy-MM-dd HH:mm:ss')
            snapshot_file = $snapName
            size_bytes    = $snapSize
            head_sha      = $headSha
            refs_sha      = $fp
            gc_seconds    = $gcSec
        }
        $existing = @()
        if (Test-Path -LiteralPath $historyFile) {
            try { $existing = @(Import-Csv -LiteralPath $historyFile -ErrorAction SilentlyContinue) } catch { $existing = @() }
        }
        $existing += $histRow
        $existing | Export-Csv -LiteralPath $historyFile -NoTypeInformation -Encoding UTF8

        $deleted = Invoke-Retention -RepoDir $repoDir -HistoryFile $historyFile -H $h -D $d -W $w -M $m

        Clear-LiveProgress
        $detail = "{0} ({1}, gc {2}s)" -f (Format-Size $snapSize), $snapName, $gcSec
        if ($deleted -gt 0) { $detail += " (-$deleted old)" }
        Write-Status "OK" $display $detail
        Add-StatusRow $display "OK" $sw.ElapsedMilliseconds $snapName $snapSize

        if ($IncludeReleases -and $parsed.Host -eq 'github.com') {
            Write-LiveProgress $idx $total $display "releases"
            Invoke-Releases -Path $parsed.Path -RepoDir $repoDir -Display $display
            Clear-LiveProgress
        }

        $okCount++
        if ($idx -lt $total) { Start-Sleep -Seconds ($DelaySec + (Get-Random -Minimum 0 -Maximum ($JitterSec + 1))) }
    }

    Write-Host ""
    Write-Host "=== Summary ===" -ForegroundColor Cyan
    Write-Host ("OK: {0}  SKIP: {1}  WARN: {2}  FEHL: {3}" -f $okCount, $skipCount, $warnCount, $fehlCount)
    if ($script:ProblemsThisRun.Count -gt 0) {
        Write-Host ""
        Write-Host "=== Problems this run ===" -ForegroundColor Yellow
        foreach ($p in $script:ProblemsThisRun) {
            Write-Host ("  [{0}] {1,-9} {2}  {3}" -f $p.timestamp, $p.error_class, $p.repo, $p.message)
        }
    }

    $snapRoot = Join-Path $Root "snapshots"
    if (Test-Path -LiteralPath $snapRoot) {
        Get-ChildItem -LiteralPath $snapRoot -Recurse -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $dirPath = $_.FullName
            $hist = Join-Path $dirPath "history.csv"
            if (-not (Test-Path -LiteralPath $hist)) { return }
            $rows = @()
            try { $rows = @(Import-Csv -LiteralPath $hist -ErrorAction SilentlyContinue) } catch { return }
            $rows = $rows | Sort-Object { [datetime]::ParseExact($_.timestamp, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture) } -Descending
            $rel = $dirPath.Substring($snapRoot.Length).TrimStart('\','/') -replace '\\','/'

            $sb = New-Object System.Text.StringBuilder
            [void]$sb.AppendLine('<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + (Escape-Html $rel) + '</title>')
            [void]$sb.AppendLine('<style>body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;margin:20px;color:#222;background:#fafafa}h1{font-size:16px;font-weight:normal;color:#333}table{border-collapse:collapse;width:100%;margin-bottom:20px}th,td{padding:4px 10px;text-align:left;border-bottom:1px solid #eee;font-size:12px;font-family:ui-monospace,Consolas,monospace}th{background:#f0f0f0;color:#555;font-weight:normal}a{color:#06c;text-decoration:none}a:hover{text-decoration:underline}.gen{color:#aaa;font-size:11px;margin-top:20px}</style></head><body>')
            [void]$sb.AppendLine('<h1>' + (Escape-Html $rel) + '</h1>')
            [void]$sb.AppendLine('<table><tr><th>Snapshot</th><th>Datum</th><th>Gr&ouml;&szlig;e</th><th>HEAD</th><th>gc</th></tr>')
            foreach ($r in $rows) {
                $exists = Test-Path -LiteralPath (Join-Path $dirPath $r.snapshot_file)
                $sizeStr = if ($exists) { Format-Size ([long]$r.size_bytes) } else { '(deleted)' }
                $headShort = if ($r.head_sha) { $r.head_sha.Substring(0, [Math]::Min(7, $r.head_sha.Length)) } else { '-' }
                $link = if ($exists) { '<a href="' + (Escape-Html $r.snapshot_file) + '">' + (Escape-Html $r.snapshot_file) + '</a>' } else { Escape-Html $r.snapshot_file }
                [void]$sb.AppendLine('<tr><td>' + $link + '</td><td>' + (Escape-Html $r.timestamp) + '</td><td>' + $sizeStr + '</td><td>' + $headShort + '</td><td>' + $r.gc_seconds + 's</td></tr>')
            }
            [void]$sb.AppendLine('</table>')
            [void]$sb.AppendLine('<div class="gen">generiert: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '</div>')
            [void]$sb.AppendLine('</body></html>')
            $sb.ToString() | Out-File -LiteralPath (Join-Path $dirPath "index.html") -Encoding UTF8
        }
    }

    $allStatus = @()
    Get-ChildItem -LiteralPath $Root -Filter 'status-*.csv' -ErrorAction SilentlyContinue | ForEach-Object {
        try { $allStatus += @(Import-Csv -LiteralPath $_.FullName -ErrorAction SilentlyContinue) } catch { }
    }
    $latest = @{}
    foreach ($row in $allStatus) {
        if (-not $latest.ContainsKey($row.repo) -or $row.timestamp -gt $latest[$row.repo].timestamp) {
            $latest[$row.repo] = $row
        }
    }

    $allProblems = @()
    Get-ChildItem -LiteralPath $Root -Filter 'problems-*.csv' -ErrorAction SilentlyContinue | ForEach-Object {
        try { $allProblems += @(Import-Csv -LiteralPath $_.FullName -ErrorAction SilentlyContinue) } catch { }
    }
    $allProblems = @($allProblems | Sort-Object timestamp -Descending | Select-Object -First 200)

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Repo Archiver</title>')
    [void]$sb.AppendLine('<style>body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;margin:20px;color:#222;background:#fafafa}h1{font-size:16px;font-weight:normal;color:#333;margin-top:30px}table{border-collapse:collapse;width:100%;margin-bottom:20px}th,td{padding:4px 10px;text-align:left;border-bottom:1px solid #eee;font-size:12px;font-family:ui-monospace,Consolas,monospace}th{background:#f0f0f0;color:#555;font-weight:normal}tr.ok{color:#197}tr.skip{color:#888}tr.warn{color:#a80}tr.fehl{color:#c33}a{color:#06c;text-decoration:none}a:hover{text-decoration:underline}.gen{color:#aaa;font-size:11px;margin-top:30px}</style></head><body>')
    [void]$sb.AppendLine('<h1>Repo Archiver - Stand ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '</h1>')
    [void]$sb.AppendLine('<table><tr><th>Repo</th><th>Status</th><th>Letzter Snapshot</th><th>Gr&ouml;&szlig;e</th></tr>')
    foreach ($k in ($latest.Keys | Sort-Object)) {
        $row = $latest[$k]
        $cls = switch ($row.status) { 'OK' {'ok'} 'SKIP' {'skip'} 'WARN' {'warn'} 'FEHL' {'fehl'} default {''} }
        $link = 'snapshots/' + ($row.repo -replace '\\','/') + '/index.html'
        $snapCell = if ($row.snapshot_file) {
            '<a href="' + (Escape-Html $link) + '">' + (Escape-Html $row.snapshot_file) + '</a>'
        } else {
            '<a href="' + (Escape-Html $link) + '">(Liste)</a>'
        }
        $sizeCell = if ($row.snapshot_file) { Format-Size ([long]$row.snapshot_size_bytes) } else { '-' }
        [void]$sb.AppendLine('<tr class="' + $cls + '"><td>' + (Escape-Html $row.repo) + '</td><td>' + $row.status + '</td><td>' + $snapCell + '</td><td>' + $sizeCell + '</td></tr>')
    }
    [void]$sb.AppendLine('</table>')
    [void]$sb.AppendLine('<h1>Probleme (neueste zuerst, max 200)</h1>')
    if ($allProblems.Count -eq 0) {
        [void]$sb.AppendLine('<p style="color:#888;font-size:12px">keine Probleme</p>')
    } else {
        [void]$sb.AppendLine('<table><tr><th>Zeit</th><th>Repo</th><th>Klasse</th><th>Meldung</th></tr>')
        foreach ($p in $allProblems) {
            $cls = if ($p.error_class -eq 'WARN') { 'warn' } else { 'fehl' }
            [void]$sb.AppendLine('<tr class="' + $cls + '"><td>' + (Escape-Html $p.timestamp) + '</td><td>' + (Escape-Html $p.repo) + '</td><td>' + (Escape-Html $p.error_class) + '</td><td>' + (Escape-Html $p.message) + '</td></tr>')
        }
        [void]$sb.AppendLine('</table>')
    }
    [void]$sb.AppendLine('<div class="gen">generiert: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  |  run: ' + $RunId + '  |  mode: ' + $Mode + '</div>')
    [void]$sb.AppendLine('</body></html>')
    $sb.ToString() | Out-File -LiteralPath (Join-Path $Root "index.html") -Encoding UTF8

    return @{
        OkCount = $okCount; SkipCount = $skipCount
        WarnCount = $warnCount; FehlCount = $fehlCount
        Problems = $script:ProblemsThisRun
        Error = $null
    }

    } catch {
        return @{
            OkCount = $okCount; SkipCount = $skipCount
            WarnCount = $warnCount; FehlCount = $fehlCount
            Problems = $script:ProblemsThisRun
            Error = $_.Exception.Message
            ErrorType = $_.Exception.GetType().FullName
            ErrorLine = $_.InvocationInfo.ScriptLineNumber
            ErrorStack = $_.ScriptStackTrace
        }
    }
}

# ========================================================================
# SECTION 11 - TEST HARNESS
# ========================================================================

function Initialize-TestEnv {
    param([string]$TestRoot)
    $src  = Join-Path $TestRoot "src"
    $bare = Join-Path $TestRoot "bare.git"

    if (-not (Test-Path -LiteralPath (Join-Path $src ".git"))) {
        if (-not (Test-Path -LiteralPath $src)) { New-Item -ItemType Directory -Path $src -Force | Out-Null }
        & $Git -C $src init -q 2>$null | Out-Null
        & $Git -C $src checkout -q -b main 2>$null | Out-Null
        & $Git -C $src config user.email "test@test.local" 2>$null
        & $Git -C $src config user.name  "test"            2>$null
        "hello from test" | Out-File -LiteralPath (Join-Path $src "README.md") -Encoding UTF8
        & $Git -C $src add . 2>$null | Out-Null
        & $Git -C $src commit -q -m "init" 2>$null | Out-Null
        "second file" | Out-File -LiteralPath (Join-Path $src "second.txt") -Encoding UTF8
        & $Git -C $src add . 2>$null | Out-Null
        & $Git -C $src commit -q -m "second" 2>$null | Out-Null
    }

    if (Test-Path -LiteralPath $bare) {
        & $Git -C $bare fetch -q origin 2>$null | Out-Null
    } else {
        & $Git clone -q --bare $src $bare 2>$null | Out-Null
    }

    $reposFile = Join-Path $TestRoot "repos.txt"
    $uri = "file:///" + ($bare -replace '\\', '/')
    @(
        "# Test environment (auto-generated by -Mode Test)",
        "# Safe to delete the whole test\ directory to reset.",
        $uri
    ) -join "`r`n" | Out-File -LiteralPath $reposFile -Encoding UTF8

    return [pscustomobject]@{ Bare = $bare; Uri = $uri; ReposFile = $reposFile }
}

function Add-TestStep {
    param([string]$Id, [string]$Name, [bool]$Ok, [string]$Detail)
    $script:TestSteps.Add([pscustomobject]@{ id = $Id; name = $Name; ok = $Ok; detail = $Detail }) | Out-Null
    $tag = if ($Ok) { 'PASS' } else { 'FAIL' }
    $col = if ($Ok) { 'Green' } else { 'Red' }
    Write-Host ("  [{0}] {1,-22} {2}  {3}" -f $Id, $Name, $tag, $Detail) -ForegroundColor $col
}

function Add-TestError {
    param([string]$StepId, [hashtable]$Info)
    $script:TestErrors.Add([pscustomobject]@{
        step    = $StepId
        type    = $Info.type
        message = $Info.message
        line    = $Info.line
        stack   = $Info.stack
    }) | Out-Null
}

function Convert-ErrorRecord {
    param($Err)
    return @{
        type    = $Err.Exception.GetType().FullName
        message = $Err.Exception.Message
        line    = $Err.InvocationInfo.ScriptLineNumber
        stack   = $Err.ScriptStackTrace
    }
}

function Convert-PipelineError {
    param($Result)
    return @{
        type    = if ($Result.ErrorType) { $Result.ErrorType } else { 'PipelineError' }
        message = $Result.Error
        line    = $Result.ErrorLine
        stack   = $Result.ErrorStack
    }
}

function Invoke-TestHarness {
    param([string]$TestRoot)

    $script:TestSteps  = New-Object System.Collections.ArrayList
    $script:TestErrors = New-Object System.Collections.ArrayList
    $startedAt  = Get-Date
    $swTotal    = [System.Diagnostics.Stopwatch]::StartNew()

    Write-Host ""
    Write-Host "=== TEST HARNESS ===" -ForegroundColor Cyan
    Write-Host "root: $TestRoot"

    $envOk = $false
    try {
        $envInfo = Initialize-TestEnv -TestRoot $TestRoot
        Add-TestStep "01" "env_setup" $true ("bare=" + $envInfo.Bare)
        $envOk = $true
    } catch {
        Add-TestStep "01" "env_setup" $false $_.Exception.Message
        Add-TestError "01" (Convert-ErrorRecord $_)
    }
    if (-not $envOk) { return (Complete-TestReport -TestRoot $TestRoot -StartedAt $startedAt -SwTotal $swTotal) }

    try {
        $runId1 = "t-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + "-1"
        $r1 = Invoke-ArchivePipeline -Root $TestRoot -DryRun $false -IncludeReleases $false -RunId $runId1
        $ok = ($r1.OkCount -eq 1) -and (-not $r1.Error)
        $detail = "ok=$($r1.OkCount) skip=$($r1.SkipCount) warn=$($r1.WarnCount) fehl=$($r1.FehlCount)"
        if ($r1.Error) { $detail += " err=$($r1.Error)" }
        Add-TestStep "02" "run1_first" $ok $detail
        if (-not $ok) { Add-TestError "02" (Convert-PipelineError $r1) }
    } catch {
        Add-TestStep "02" "run1_first" $false $_.Exception.Message
        Add-TestError "02" (Convert-ErrorRecord $_)
    }

    $snaps = @()
    try {
        $snaps = @(Get-ChildItem -Recurse -Path (Join-Path $TestRoot "snapshots") -Filter "snap-*.7z" -ErrorAction SilentlyContinue)
        $ok = $snaps.Count -ge 1
        Add-TestStep "03" "snapshot_exists" $ok ("count=$($snaps.Count)")
    } catch {
        Add-TestStep "03" "snapshot_exists" $false $_.Exception.Message
        Add-TestError "03" (Convert-ErrorRecord $_)
    }

    try {
        if ($snaps.Count -ge 1) {
            $testProc = Start-Process -FilePath $sevenZipPath -ArgumentList @("t", ('"' + $snaps[0].FullName + '"')) -Wait -PassThru -WindowStyle Hidden
            $ok = ($testProc.ExitCode -eq 0)
            Add-TestStep "04" "snapshot_7z_valid" $ok ("exit=$($testProc.ExitCode)")
        } else {
            Add-TestStep "04" "snapshot_7z_valid" $false "no snapshot to test"
        }
    } catch {
        Add-TestStep "04" "snapshot_7z_valid" $false $_.Exception.Message
        Add-TestError "04" (Convert-ErrorRecord $_)
    }

    try {
        $hists = @(Get-ChildItem -Recurse -Path (Join-Path $TestRoot "snapshots") -Filter "history.csv" -ErrorAction SilentlyContinue)
        $rows = if ($hists.Count -gt 0) { @(Import-Csv -LiteralPath $hists[0].FullName) } else { @() }
        $ok = ($rows.Count -eq 1)
        Add-TestStep "05" "history_1_row" $ok ("rows=$($rows.Count)")
    } catch {
        Add-TestStep "05" "history_1_row" $false $_.Exception.Message
        Add-TestError "05" (Convert-ErrorRecord $_)
    }

    try {
        $rootIndex = Test-Path -LiteralPath (Join-Path $TestRoot "index.html")
        $repoIndexes = @(Get-ChildItem -Recurse -Path (Join-Path $TestRoot "snapshots") -Filter "index.html" -ErrorAction SilentlyContinue)
        $ok = $rootIndex -and ($repoIndexes.Count -ge 1)
        Add-TestStep "06" "html_generated" $ok ("root=$rootIndex repo=$($repoIndexes.Count)")
    } catch {
        Add-TestStep "06" "html_generated" $false $_.Exception.Message
        Add-TestError "06" (Convert-ErrorRecord $_)
    }

    try {
        Start-Sleep -Seconds 1
        $runId2 = "t-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + "-2"
        $r2 = Invoke-ArchivePipeline -Root $TestRoot -DryRun $false -IncludeReleases $false -RunId $runId2
        $ok = ($r2.SkipCount -eq 1) -and ($r2.OkCount -eq 0) -and (-not $r2.Error)
        $detail = "ok=$($r2.OkCount) skip=$($r2.SkipCount) fehl=$($r2.FehlCount)"
        if ($r2.Error) { $detail += " err=$($r2.Error)" }
        Add-TestStep "07" "run2_skip" $ok $detail
        if (-not $ok) { Add-TestError "07" (Convert-PipelineError $r2) }
    } catch {
        Add-TestStep "07" "run2_skip" $false $_.Exception.Message
        Add-TestError "07" (Convert-ErrorRecord $_)
    }

    try {
        $snapsAfter = @(Get-ChildItem -Recurse -Path (Join-Path $TestRoot "snapshots") -Filter "snap-*.7z" -ErrorAction SilentlyContinue)
        $ok = ($snapsAfter.Count -eq 1)
        Add-TestStep "08" "no_dup_snapshot" $ok ("count=$($snapsAfter.Count)")
    } catch {
        Add-TestStep "08" "no_dup_snapshot" $false $_.Exception.Message
        Add-TestError "08" (Convert-ErrorRecord $_)
    }

    try {
        $srcDir  = Join-Path $TestRoot "src"
        $bareDir = Join-Path $TestRoot "bare.git"
        "change-" + (Get-Date -Format 'HHmmss') | Out-File -LiteralPath (Join-Path $srcDir "change.txt") -Encoding UTF8
        & $Git -C $srcDir add . 2>$null | Out-Null
        & $Git -C $srcDir commit -q -m "test change" 2>$null | Out-Null
        & $Git -C $srcDir push -q $bareDir --all 2>$null | Out-Null
        Start-Sleep -Seconds 1
        $runId3 = "t-" + (Get-Date -Format 'yyyyMMdd-HHmmss') + "-3"
        $r3 = Invoke-ArchivePipeline -Root $TestRoot -DryRun $false -IncludeReleases $false -RunId $runId3
        $ok = ($r3.OkCount -eq 1) -and (-not $r3.Error)
        $detail = "ok=$($r3.OkCount) skip=$($r3.SkipCount)"
        if ($r3.Error) { $detail += " err=$($r3.Error)" }
        Add-TestStep "09" "run3_change_ok" $ok $detail
        if (-not $ok) { Add-TestError "09" (Convert-PipelineError $r3) }
    } catch {
        Add-TestStep "09" "run3_change_ok" $false $_.Exception.Message
        Add-TestError "09" (Convert-ErrorRecord $_)
    }

    try {
        $snapsFinal = @(Get-ChildItem -Recurse -Path (Join-Path $TestRoot "snapshots") -Filter "snap-*.7z" -ErrorAction SilentlyContinue)
        $ok = ($snapsFinal.Count -eq 2)
        Add-TestStep "10" "two_snapshots" $ok ("count=$($snapsFinal.Count)")
    } catch {
        Add-TestStep "10" "two_snapshots" $false $_.Exception.Message
        Add-TestError "10" (Convert-ErrorRecord $_)
    }

    return (Complete-TestReport -TestRoot $TestRoot -StartedAt $startedAt -SwTotal $swTotal)
}

function Complete-TestReport {
    param([string]$TestRoot, [datetime]$StartedAt, [System.Diagnostics.Stopwatch]$SwTotal)
    $SwTotal.Stop()

    $diag = @{}
    try { $diag.git_version  = ((& $Git --version 2>$null) | Out-String).Trim() } catch { $diag.git_version = "?" }
    try {
        $zlines = @(& $sevenZipPath 2>$null)
        if ($zlines.Count -ge 2)      { $diag.sevenzip_version = $zlines[1].ToString().Trim() }
        elseif ($zlines.Count -eq 1)  { $diag.sevenzip_version = $zlines[0].ToString().Trim() }
        else                          { $diag.sevenzip_version = "?" }
    } catch { $diag.sevenzip_version = "?" }
    try { $diag.pwsh_version = $PSVersionTable.PSVersion.ToString() } catch { $diag.pwsh_version = "?" }

    $snapRoot = Join-Path $TestRoot "snapshots"
    $diag.snapshot_count = if (Test-Path $snapRoot) { @(Get-ChildItem -Recurse -Path $snapRoot -Filter "snap-*.7z" -ErrorAction SilentlyContinue).Count } else { 0 }
    $diag.part_count     = if (Test-Path $snapRoot) { @(Get-ChildItem -Recurse -Path $snapRoot -Filter "snap-*.7z.part" -ErrorAction SilentlyContinue).Count } else { 0 }
    $diag.html_count     = if (Test-Path $snapRoot) { @(Get-ChildItem -Recurse -Path $snapRoot -Filter "index.html" -ErrorAction SilentlyContinue).Count } else { 0 }
    $diag.root_html      = Test-Path -LiteralPath (Join-Path $TestRoot "index.html")
    $hists = if (Test-Path $snapRoot) { @(Get-ChildItem -Recurse -Path $snapRoot -Filter "history.csv" -ErrorAction SilentlyContinue) } else { @() }
    $diag.history_rows = 0
    foreach ($h in $hists) { try { $diag.history_rows += @(Import-Csv -LiteralPath $h.FullName).Count } catch { } }
    $diag.lock_held = Test-Path -LiteralPath (Join-Path $TestRoot "lock.pid")

    $verdict = if ($script:TestErrors.Count -eq 0 -and (($script:TestSteps | Where-Object { -not $_.ok }).Count -eq 0)) { "PASS" } else { "FAIL" }
    $exitCode = if ($verdict -eq "PASS") { 0 } else { 1 }

    $report = [pscustomobject]@{
        script = [pscustomobject]@{
            name = "Archive-Repos.ps1"
            mode = "Test"
            git  = $diag.git_version
            sevenzip = $diag.sevenzip_version
            pwsh = $diag.pwsh_version
        }
        root        = $TestRoot
        started     = $StartedAt.ToString('yyyy-MM-dd HH:mm:ss')
        duration_ms = $SwTotal.ElapsedMilliseconds
        steps       = $script:TestSteps
        errors      = $script:TestErrors
        diagnostics = $diag
        verdict     = $verdict
        exit_code   = $exitCode
    }

    try { $report | ConvertTo-Json -Depth 10 | Out-File -LiteralPath (Join-Path $TestRoot "test-report.json") -Encoding UTF8 } catch { }

    try {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine("TEST REPORT - $verdict")
        [void]$sb.AppendLine("root: $TestRoot")
        [void]$sb.AppendLine("duration: $($SwTotal.ElapsedMilliseconds) ms")
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("STEPS:")
        foreach ($s in $script:TestSteps) {
            [void]$sb.AppendLine(("  [{0}] {1,-22} {2}  {3}" -f $s.id, $s.name, $(if ($s.ok) { 'PASS' } else { 'FAIL' }), $s.detail))
        }
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("ERRORS:")
        if ($script:TestErrors.Count -eq 0) { [void]$sb.AppendLine("  (none)") }
        else {
            foreach ($e in $script:TestErrors) {
                [void]$sb.AppendLine("  step=$($e.step)  type=$($e.type)  line=$($e.line)")
                [void]$sb.AppendLine("    msg: $($e.message)")
                if ($e.stack) { [void]$sb.AppendLine("    stack: $($e.stack)") }
            }
        }
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("DIAGNOSTICS:")
        foreach ($k in ($diag.Keys | Sort-Object)) { [void]$sb.AppendLine("  $k = $($diag[$k])") }
        $sb.ToString() | Out-File -LiteralPath (Join-Path $TestRoot "test-report.txt") -Encoding UTF8
    } catch { }

    Write-Host ""
    if ($verdict -eq "PASS") { Write-Host "=== TEST VERDICT: PASS ===" -ForegroundColor Green }
    else {
        Write-Host "=== TEST VERDICT: FAIL ===" -ForegroundColor Red
        foreach ($e in $script:TestErrors) {
            Write-Host ("  step {0}: {1}" -f $e.step, $e.message) -ForegroundColor Red
            if ($e.line) { Write-Host ("    at line {0}" -f $e.line) -ForegroundColor DarkRed }
        }
    }
    Write-Host ""
    Write-Host "report: $(Join-Path $TestRoot 'test-report.json')" -ForegroundColor DarkGray
    Write-Host "        $(Join-Path $TestRoot 'test-report.txt')"  -ForegroundColor DarkGray

    return [pscustomobject]@{ Verdict = $verdict; ExitCode = $exitCode }
}

# ========================================================================
# SECTION 12 - ENTRY POINT (embedded repo list + dispatch)
# ========================================================================

$EmbeddedRepos = @(
    "# === Gitea git.gtahub.st - DMCA-critical, archived first ===",
    "https://git.gtahub.st/TrustNo1/Darner",
    "https://git.gtahub.st/ByBogdy/victory-bogdy",
    "https://git.gtahub.st/larp-more-better/larp-more-better",
    "https://git.gtahub.st/MrEikka/jaxe",
    "https://git.gtahub.st/zslayerhq/ZSlayerHQ-ALFRED",
    "https://git.gtahub.st/recklessfish/CNF-Larp",
    "",
    "# === git.gtahub.st/github/* (gtahub mirrors of GitHub repos) ===",
    "https://git.gtahub.st/github/trustno1-coder--VIctory-NVIDIA",
    "https://git.gtahub.st/github/codec-d--cool_fox",
    "https://git.gtahub.st/github/Belobug--VIctory-Belobug-AMD",
    "https://git.gtahub.st/github/readmet3xt-lab--foxhound",
    "https://git.gtahub.st/github/TaynanGT--Vice-Tay",
    "https://git.gtahub.st/github/ReTerryDavis--ReVIctory",
    "https://git.gtahub.st/github/avatarmanz--VIctory-7900XTX",
    "https://git.gtahub.st/github/fxceless--blackbebec",
    "https://git.gtahub.st/github/SandBar-developer--VIctory-SandBar",
    "https://git.gtahub.st/github/lepotane--VIctory-leonida",
    "https://git.gtahub.st/github/VGLALALA--ReVictory-RDNA3",
    "https://git.gtahub.st/github/tshadofr--Leila",
    "",
    "# === GitHub ===",
    "https://github.com/iceboerg00/larp-amd",
    "https://github.com/skuza-oss/vodka",
    "https://github.com/VGLALALA/vodka-rdna",
    "https://github.com/VGLALALA/ReVictory-RDNA3",
    "https://github.com/recompdev/tequila",
    "https://github.com/ka1qux/clancy-larp",
    "https://github.com/shadder6/SHADDER",
    "https://github.com/ByBogdy/victory-bogdy",
    "https://github.com/ReTerryDavis/ReVIctory",
    "https://github.com/MahanYTT/VIctory-MA",
    "https://github.com/larpxiaohu/victory-xiaohu",
    "https://github.com/gamingwithhomie/larp",
    "https://github.com/0Arbor0/Arbor-mix",
    "https://github.com/larpcity/larp",
    "https://github.com/monte-alt/vesper",
    "https://github.com/dazacode/vilauncher",
    "https://github.com/motherforge/mothercore",
    "https://github.com/tshadofr/Leila",
    "",
    "# === Other hosts ===",
    "https://git.larpcity.xyz/larpcity/larpcity-neo",
    "https://git.larpcity.xyz/larpcity/larp",
    "https://oceanport.site/SpaYco/OceanDrive",
    "",
    "# TODO: Gimzzy V4.8 - owner missing, add URL and uncomment",
    "# https://git.gtahub.st/OWNER/Gimzzy"
)

# Validate drive for Root before touching the filesystem.
$rootQualifier = $null
try { $rootQualifier = [System.IO.Path]::GetPathRoot($Root) } catch { }
if ($rootQualifier -and $rootQualifier -match '^[A-Za-z]:\\$') {
    if (-not (Test-Path -LiteralPath $rootQualifier -ErrorAction SilentlyContinue)) {
        Write-Host ("Setup error: drive '{0}' does not exist (Root = '{1}')." -f $rootQualifier.TrimEnd('\'), $Root) -ForegroundColor Red
        Write-Host "  Pass -Root <existing-path> (e.g. -Root C:\RepoArchive) or create the drive." -ForegroundColor Yellow
        exit 3
    }
}

if (-not (Test-Path -LiteralPath $Root)) {
    try {
        New-Item -ItemType Directory -Path $Root -Force -ErrorAction Stop | Out-Null
    } catch [System.IO.DriveNotFoundException] {
        Write-Host ("Setup error: drive for Root '{0}' does not exist." -f $Root) -ForegroundColor Red
        Write-Host "  Pass -Root <existing-path>." -ForegroundColor Yellow
        exit 3
    } catch {
        Write-Host ("Setup error: cannot create Root '{0}': {1}" -f $Root, $_.Exception.Message) -ForegroundColor Red
        exit 3
    }
}
$Root = (Resolve-Path -LiteralPath $Root).Path

if (-not $AllowGitPrompt) {
    $env:GIT_TERMINAL_PROMPT = "0"
    $env:GIT_ASKPASS         = "echo"
}

if ($Mode -eq 'Test') {
    $testRoot = Join-Path $Root "test"
    if (-not (Test-Path -LiteralPath $testRoot)) {
        New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
    }
    $result = Invoke-TestHarness -TestRoot $testRoot
    exit $result.ExitCode
}

$lockFile = Join-Path $Root "lock.pid"
if (Test-Path -LiteralPath $lockFile) {
    $held = $false
    try {
        $existingPid = [int]((Get-Content -LiteralPath $lockFile -Raw).Trim())
        $proc = Get-Process -Id $existingPid -ErrorAction SilentlyContinue
        if ($proc -and $proc.ProcessName -match '^(powershell|pwsh)$') { $held = $true }
    } catch { }
    if ($held) {
        Write-Host "Another instance is already running (lock held). Exiting." -ForegroundColor Yellow
        exit 2
    }
}
try { $PID | Out-File -LiteralPath $lockFile -Encoding ASCII -NoNewline -Force }
catch {
    Write-Host "Setup error: cannot write lock file $lockFile : $($_.Exception.Message)" -ForegroundColor Red
    exit 3
}

$reposFile = Join-Path $Root "repos.txt"
if (-not (Test-Path -LiteralPath $reposFile)) {
    $EmbeddedRepos -join "`r`n" | Out-File -LiteralPath $reposFile -Encoding UTF8
    Write-Host "Seeded $reposFile from embedded list. Verify the two VERIFY/TODO entries, then re-run." -ForegroundColor Yellow
    Remove-Item -LiteralPath $lockFile -Force -ErrorAction SilentlyContinue
    exit 3
}

$DryRun          = ($Mode -eq 'Dry')
$IncludeReleases = ($Mode -eq 'Serious')
$runId           = Get-Date -Format 'yyyyMMdd-HHmmss'

try {
    $res = Invoke-ArchivePipeline -Root $Root -DryRun $DryRun -IncludeReleases $IncludeReleases -RunId $runId
} finally {
    Remove-Item -LiteralPath $lockFile -Force -ErrorAction SilentlyContinue
}

if ($res.Error) {
    Write-Host ""
    Write-Host "PIPELINE ERROR: $($res.Error)" -ForegroundColor Red
    if ($res.ErrorLine)  { Write-Host "  at line $($res.ErrorLine)" -ForegroundColor DarkRed }
    if ($res.ErrorStack) { Write-Host "  stack: $($res.ErrorStack)" -ForegroundColor DarkRed }
    exit 1
}

if ($script:HadProblem) { exit 1 }
exit 0
