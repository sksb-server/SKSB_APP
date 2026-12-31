[CmdletBinding()]
param(
    [Parameter(Position = 0, Mandatory = $false, HelpMessage = "Optional version (e.g. 1.1.0 or v1.1.0). Omit to auto-increment patch.")]
    [string]$ReleaseVersion = "",

    [Parameter(Mandatory = $false)]
    [string]$ServerHost = "http://192.168.30.20:5000",

    [Parameter(Mandatory = $false, HelpMessage = "Build and zip only; skip upload and version.json update.")]
    [switch]$SkipUpload,

    [Parameter(Mandatory = $false, HelpMessage = "Optional list of user-facing update notes bundled into release_notes.json.")]
    [string[]]$ReleaseNotes = @(),

    [Parameter(Mandatory = $false, HelpMessage = "Skip trimming merged local/remote branches after a successful deploy.")]
    [switch]$SkipBranchTrim
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$StagingDir = Join-Path $ScriptDir "publish_staging"
$ZipOut = Join-Path $ScriptDir "SKSB_Release_Package.zip"
$VersionFile = Join-Path $ScriptDir "version.json"
$ReleaseNotesFile = Join-Path $ScriptDir "release_notes.json"

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " [SKSB System] Building Production Release Package" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

# 0. Fail fast if the server is offline (skip with -SkipUpload)
if (-not $SkipUpload) {
    function Test-HostReachable([string]$Url) {
        try {
            $u = [Uri]$Url
            $tcp = New-Object System.Net.Sockets.TcpClient
            $iar = $tcp.BeginConnect($u.Host, $u.Port, $null, $null)
            $ok = $iar.AsyncWaitHandle.WaitOne(2000) -and $tcp.Connected
            $tcp.Close()
            return $ok
        } catch { return $false }
    }

    if ([string]::IsNullOrWhiteSpace($ServerHost)) { $ServerHost = "http://192.168.30.20:5000" }
    if (-not (Test-HostReachable $ServerHost)) {
        throw "SERVER OFFLINE: cannot connect to $ServerHost. Start the update service (or pass -ServerHost / -SkipUpload) and try again."
    }
    Write-Host "Update server: $ServerHost" -ForegroundColor Green
}
# 1. Clean previous staging artifacts
if (Test-Path $StagingDir) { Remove-Item $StagingDir -Recurse -Force }
if (Test-Path $ZipOut) { Remove-Item $ZipOut -Force }
New-Item -ItemType Directory -Path (Join-Path $StagingDir "Templates") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $StagingDir "AddIns") -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $StagingDir "Localization") -Force | Out-Null

# 2. Determine Version: Manual Override vs Auto-Increment
$CurrentVerStr = "1.0.0"
if (Test-Path $VersionFile) {
    try {
        $json = Get-Content $VersionFile -Raw | ConvertFrom-Json
        if ($json.version) { $CurrentVerStr = $json.version }
    } catch { }
}

$CleanExplicitVer = $ReleaseVersion.Trim().TrimStart('v','V')

if (-not [string]::IsNullOrWhiteSpace($CleanExplicitVer)) {
    if (-not [System.Version]::TryParse($CleanExplicitVer, [ref]$null)) {
        Write-Error "Invalid version format '$ReleaseVersion'. Must follow standard format like 1.1.0 or 2.0.0."
        exit 1
    }
    $FinalVersion = $CleanExplicitVer
    Write-Host "Using Specified Version : v$FinalVersion" -ForegroundColor Green
} else {
    if ([System.Version]::TryParse($CurrentVerStr, [ref]$null)) {
        $v = [System.Version]::Parse($CurrentVerStr)
        $newPatch = [Math]::Max(0, $v.Build) + 1
        $FinalVersion = "$($v.Major).$($v.Minor).$newPatch"
    } else {
        $parts = $CurrentVerStr.Split('.')
        if ($parts.Length -ge 3) {
            $parts[2] = [string]([int]$parts[2] + 1)
            $FinalVersion = [string]::Join('.', $parts[0..2])
        } else {
            $FinalVersion = "1.0.1"
        }
    }
    Write-Host "Auto-Incremented Version: v$CurrentVerStr -> v$FinalVersion" -ForegroundColor Yellow
}

# 3. Build everything in Release (deterministic: never package stale/Debug binaries)
function Invoke-ReleaseBuild([string]$Target) {
    Write-Host "Building (Release): $Target" -ForegroundColor Cyan
    & dotnet build $Target -c Release --nologo -v:minimal
    if ($LASTEXITCODE -ne 0) { throw "Release build failed for '$Target' (exit code $LASTEXITCODE). Aborting publish." }
}

$SlnxPath = Join-Path $ScriptDir "SKSB_App.slnx"
$SlnxText = Get-Content $SlnxPath -Raw
Invoke-ReleaseBuild $SlnxPath
# Out-of-solution modules are optional: a failed build skips the module (its stale output is never packaged).
$SkippedModules = @()
foreach ($extra in @("ProjectManager", "ScheduleManager", "ClaimManager", "InventoryManager")) {
    $csproj = Join-Path $ScriptDir "$extra\$extra.csproj"
    if ((Test-Path $csproj) -and ($SlnxText -notmatch [regex]::Escape("$extra/$extra.csproj"))) {
        try { Invoke-ReleaseBuild $csproj }
        catch { Write-Warning "$extra skipped: $($_.Exception.Message)"; $SkippedModules += $extra }
    }
}

# 3b. Publish standalone single-file Launcher (SKSB_App.exe); distributed separately, not part of the update zip
Write-Host "Publishing standalone Launcher (SKSB_App.exe)..." -ForegroundColor Cyan
& dotnet publish (Join-Path $ScriptDir "Launcher\Launcher.csproj") -c Release --nologo -v:minimal -p:_AutoDeployRan=true
if ($LASTEXITCODE -ne 0) { throw "Launcher single-file publish failed (exit code $LASTEXITCODE). Aborting publish." }
$LauncherExe = Join-Path $ScriptDir "Launcher\bin\Release\net8.0-windows\win-x64\publish\SKSB_App.exe"
if (-not (Test-Path $LauncherExe)) { throw "Standalone Launcher missing after publish: $LauncherExe" }
Write-Host "Standalone Launcher published: $LauncherExe" -ForegroundColor Green

# 4. Collect Portal.exe and runtime dependencies (Release only)
$PortalBin = Join-Path $ScriptDir "Portal\bin\Release\net8.0-windows"
if (-not (Test-Path $PortalBin)) { throw "Portal Release output not found: $PortalBin" }
if (-not (Test-Path (Join-Path $PortalBin "Portal.exe"))) { throw "Portal.exe missing from Release output: $PortalBin" }

Write-Host "Collecting Portal binaries from: $PortalBin"
Get-ChildItem -Path $PortalBin -File | Where-Object { $_.Extension -match '\.(exe|dll|json)$' } | ForEach-Object {
    Copy-Item $_.FullName -Destination $StagingDir -Force
}
if (-not (Test-Path (Join-Path $StagingDir "Portal.exe"))) { throw "Portal.exe was not staged." }

# Bundle the launcher as SKSB_App_Update.exe so Portal can self-update SKSB_App.exe without colliding with a running copy.
Copy-Item $LauncherExe -Destination (Join-Path $StagingDir "SKSB_App_Update.exe") -Force

# 5. Collect Templates (.xltx / .xltm)
$TemplatesSource = Join-Path $ScriptDir "Templates"
if (Test-Path $TemplatesSource) {
    Get-ChildItem -Path $TemplatesSource -Filter "*.xlt*" | ForEach-Object {
        Copy-Item $_.FullName -Destination (Join-Path $StagingDir "Templates") -Force
    }
}

# 5b. Collect Localization dictionaries (ui.<code>.json overrides read by Core Loc at runtime)
$LocalizationSource = Join-Path $ScriptDir "Core\Localization"
if (Test-Path $LocalizationSource) {
    Get-ChildItem -Path $LocalizationSource -Filter "*.json" -File | ForEach-Object {
        Copy-Item $_.FullName -Destination (Join-Path $StagingDir "Localization") -Force
    }
}

# 6. Collect AddIns strictly from each project's Release output (never Debug/obj)
$RequiredAddInProjects = @("Core", "StaffManager", "VehicleManager", "CompanyManager", "ReportGenerator")
$OptionalAddInProjects = @("ProjectManager", "ScheduleManager", "ClaimManager", "InventoryManager", "FinanceManager", "LedgerManager")
foreach ($proj in ($RequiredAddInProjects + $OptionalAddInProjects)) {
    if ($SkippedModules -contains $proj) { continue }
    $rel = Join-Path $ScriptDir "$proj\bin\Release\net8.0-windows"
    $packed = @()
    if (Test-Path (Join-Path $rel "publish")) { $packed = @(Get-ChildItem -Path (Join-Path $rel "publish") -Filter "*-packed.xll" -File) }
    if ($packed.Count -eq 0) {
        if ($RequiredAddInProjects -contains $proj) { throw "No Release *-packed.xll found for $proj in $rel\publish" }
        continue
    }
    foreach ($f in $packed) {
        Copy-Item $f.FullName -Destination (Join-Path $StagingDir "AddIns\$($f.Name.Replace('-packed',''))") -Force
    }
    Get-ChildItem -Path $rel -Filter "*.dna" -File | ForEach-Object {
        Copy-Item $_.FullName -Destination (Join-Path $StagingDir "AddIns") -Force
    }
}

# 6b. ZkBridge helper (standalone console, no Excel-DNA)
$zkRel = Join-Path $ScriptDir "ZkBridge\bin\Release\net8.0-windows"
foreach ($n in @("ZkBridge.exe","ZkBridge.dll","ZkBridge.deps.json","ZkBridge.runtimeconfig.json")) {
    $src = Join-Path $zkRel $n
    if (Test-Path $src) { Copy-Item $src -Destination (Join-Path $StagingDir "AddIns") -Force }
}

# 7. Write and stage version.json (repo copy is written only after a successful upload)
$Manifest = @{
    version = $FinalVersion
    lastUpdatedUtc = (Get-Date).ToUniversalTime().ToString("o")
    environment = "Production"
}
$ManifestJson = $Manifest | ConvertTo-Json -Depth 2
$ManifestJson | Out-File (Join-Path $StagingDir "version.json") -Encoding utf8

$CleanNotes = @($ReleaseNotes | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim() })
$ReleaseNotesJson = $null
if ($CleanNotes.Count -gt 0) {
    $History = @()
    if (Test-Path $ReleaseNotesFile) {
        try {
            $existing = Get-Content $ReleaseNotesFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($existing.PSObject.Properties['releases']) {
                $History = @($existing.releases)
            } elseif ($existing.PSObject.Properties['version'] -and $existing.PSObject.Properties['notes']) {
                $History = @($existing)
            }
        } catch { Write-Host "Could not parse existing release notes; starting fresh history." -ForegroundColor Yellow }
    }
    $NormFinal = "$FinalVersion".Trim().TrimStart('v','V')
    $History = @($History | Where-Object { $_ -and ("$($_.version)".Trim().TrimStart('v','V') -ine $NormFinal) })
    $NewEntry = [ordered]@{
        version = $FinalVersion
        date = (Get-Date).ToString("yyyy-MM-dd")
        notes = [object[]]@($CleanNotes)
    }
    $Entries = @($NewEntry)
    foreach ($h in $History) {
        $Entries += [ordered]@{ version = "$($h.version)"; date = "$($h.date)"; notes = [object[]]@($h.notes | ForEach-Object { "$_" }) }
    }
    $Entries = [object[]]@($Entries | Select-Object -First 50)
    # Build JSON via the array's own serialization so single-element lists stay arrays
    $ReleaseNotesJson = "{`n  `"releases`": " + (ConvertTo-Json -InputObject $Entries -Depth 4) + "`n}"
    $ReleaseNotesJson | Out-File (Join-Path $StagingDir "release_notes.json") -Encoding utf8
} elseif (Test-Path $ReleaseNotesFile) {
    Copy-Item $ReleaseNotesFile -Destination (Join-Path $StagingDir "release_notes.json") -Force
}
# 8. Compress Package
Compress-Archive -Path "$StagingDir\*" -DestinationPath $ZipOut -Force
Remove-Item $StagingDir -Recurse -Force
Write-Host "Package bundled: $ZipOut" -ForegroundColor Green

# 9. Upload to server (any failure aborts with a non-zero exit code)
if ($SkipUpload) { Write-Host "SkipUpload set: package built at $ZipOut (not uploaded)." -ForegroundColor Yellow; Write-Host "Distributable Launcher: $LauncherExe" -ForegroundColor Green; return }
Write-Host "Deploying to server at: $ServerHost/api/update/publish..." -ForegroundColor Yellow
$PublishUrl = "$ServerHost/api/update/publish"
$curlCmd = Get-Command curl.exe -ErrorAction SilentlyContinue
if ($curlCmd -and $curlCmd.Source) {
    & $curlCmd.Source -X POST $PublishUrl -F "package=@$ZipOut" -F "version=$FinalVersion" --fail --silent --show-error | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "curl upload failed with exit code $LASTEXITCODE" }
} else {
    Add-Type -AssemblyName System.Net.Http
    $client = New-Object System.Net.Http.HttpClient
    $client.Timeout = [TimeSpan]::FromMinutes(10)
    $content = New-Object System.Net.Http.MultipartFormDataContent
    $fileBytes = [System.IO.File]::ReadAllBytes($ZipOut)
    $zipContent = New-Object System.Net.Http.ByteArrayContent(,$fileBytes)
    $zipContent.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse("application/zip")
    $content.Add($zipContent, "package", "SKSB_Update.zip")
    $content.Add((New-Object System.Net.Http.StringContent($FinalVersion)), "version")
    $resp = $client.PostAsync($PublishUrl, $content).GetAwaiter().GetResult()
    if (-not $resp.IsSuccessStatusCode) { throw "Server upload returned status: $($resp.StatusCode)" }
}

$ManifestJson | Out-File $VersionFile -Encoding utf8
if ($ReleaseNotesJson) { $ReleaseNotesJson | Out-File $ReleaseNotesFile -Encoding utf8 }
Write-Host "DEPLOYMENT SUCCESS! Server activated version: v$FinalVersion" -ForegroundColor Green
Write-Host "Distributable Launcher: $LauncherExe" -ForegroundColor Green

function Invoke-TrimMergedBranches {
    [CmdletBinding()]
    param(
        [string]$RepoDir,
        [string]$BaseBranch = "main",
        [string]$Remote = "origin"
    )
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    $prevPrompt = $env:GIT_TERMINAL_PROMPT
    $env:GIT_TERMINAL_PROMPT = "0"
    try {
        $inside = (git -C $RepoDir rev-parse --is-inside-work-tree 2>$null)
        if ($LASTEXITCODE -ne 0 -or "$inside".Trim() -ne "true") { $global:LASTEXITCODE = 0; return }
        $topLevel = ("$(git -C $RepoDir rev-parse --show-toplevel 2>$null)".Trim() -replace '/', '\').TrimEnd('\')
        $repoPath = ((Resolve-Path $RepoDir).Path -replace '/', '\').TrimEnd('\')
        if ($topLevel -ine $repoPath) {
            Write-Host "Branch trim skipped: '$RepoDir' is not a git repository root." -ForegroundColor Yellow
            $global:LASTEXITCODE = 0
            return
        }
        git -C $RepoDir show-ref --verify --quiet "refs/heads/$BaseBranch" 2>$null
        if ($LASTEXITCODE -ne 0) {
            Write-Host "Branch trim skipped: local '$BaseBranch' not found." -ForegroundColor Yellow
            $global:LASTEXITCODE = 0
            return
        }
        $hasRemote = (@(git -C $RepoDir remote 2>$null | ForEach-Object { "$_".Trim() }) -contains $Remote)
        $global:LASTEXITCODE = 0
        $fetchOk = $false
        if ($hasRemote) {
            git -C $RepoDir fetch $Remote --prune 2>$null | Out-Null
            $fetchOk = ($LASTEXITCODE -eq 0)
            if (-not $fetchOk) {
                Write-Host "Branch trim: fetch from '$Remote' failed; skipping remote branch deletion." -ForegroundColor Yellow
                $global:LASTEXITCODE = 0
            }
        }
        $currentBranch = "$(git -C $RepoDir rev-parse --abbrev-ref HEAD 2>$null)".Trim()
        $global:LASTEXITCODE = 0
        $wtBranches = @()
        foreach ($line in @(git -C $RepoDir worktree list --porcelain 2>$null)) {
            if ("$line" -match '^branch refs/heads/(.+)$') { $wtBranches += $Matches[1].Trim() }
        }
        $global:LASTEXITCODE = 0
        $protected = @("main", "master", $BaseBranch, $currentBranch)
        $delLocal = 0; $delRemote = 0; $skipped = 0

        foreach ($raw in @(git -C $RepoDir branch --merged $BaseBranch --format="%(refname:short)" 2>$null)) {
            $b = "$raw".Trim()
            if (-not $b -or $b.StartsWith("(") -or ($protected -ccontains $b)) { continue }
            if ($wtBranches -ccontains $b) {
                $skipped++
                Write-Host "Branch trim: keeping '$b' (checked out in a worktree)." -ForegroundColor Yellow
                continue
            }
            git -C $RepoDir branch -d $b 2>$null | Out-Null
            if ($LASTEXITCODE -eq 0) { $delLocal++; Write-Host "Deleted local branch: $b" -ForegroundColor Green }
            else { Write-Host "Could not delete local branch '$b' (warning)." -ForegroundColor Yellow; $global:LASTEXITCODE = 0 }
        }
        $global:LASTEXITCODE = 0

        $remoteBaseOk = $false
        if ($hasRemote -and $fetchOk) {
            git -C $RepoDir rev-parse --verify "refs/remotes/$Remote/$BaseBranch" 2>$null | Out-Null
            $remoteBaseOk = ($LASTEXITCODE -eq 0)
            $global:LASTEXITCODE = 0
            if (-not $remoteBaseOk) { Write-Host "Branch trim: '$Remote/$BaseBranch' not found; skipping remote branch deletion." -ForegroundColor Yellow }
        }
        if ($hasRemote -and $fetchOk -and $remoteBaseOk) {
            foreach ($raw in @(git -C $RepoDir branch -r --merged "$Remote/$BaseBranch" --format="%(refname:short)" 2>$null)) {
                $r = "$raw".Trim()
                if (-not $r.StartsWith("$Remote/")) { continue }
                $rb = $r.Substring($Remote.Length + 1)
                if (-not $rb -or $rb -eq "HEAD" -or $rb -match '\s' -or ($protected -ccontains $rb)) { continue }
                git -C $RepoDir push $Remote --delete $rb 2>$null | Out-Null
                if ($LASTEXITCODE -eq 0) { $delRemote++; Write-Host "Deleted remote branch: $Remote/$rb" -ForegroundColor Green }
                else { Write-Host "Could not delete remote branch '$Remote/$rb' (warning)." -ForegroundColor Yellow; $global:LASTEXITCODE = 0 }
            }
            $global:LASTEXITCODE = 0
        }

        if ($delLocal -eq 0 -and $delRemote -eq 0 -and $skipped -eq 0) {
            Write-Host "Branch trim: no merged branches to trim." -ForegroundColor Green
        } else {
            Write-Host "Branch trim: deleted $delLocal local, $delRemote remote merged branch(es) (skipped $skipped active worktree(s))." -ForegroundColor Green
        }
    } catch {
        Write-Host "Branch trim skipped (warning): $($_.Exception.Message)" -ForegroundColor Yellow
    } finally {
        $ErrorActionPreference = $prevEap
        if ($null -eq $prevPrompt) { Remove-Item Env:GIT_TERMINAL_PROMPT -ErrorAction SilentlyContinue } else { $env:GIT_TERMINAL_PROMPT = $prevPrompt }
        $global:LASTEXITCODE = 0
    }
}

if (-not $SkipBranchTrim -and -not $SkipUpload) { Invoke-TrimMergedBranches -RepoDir $ScriptDir }