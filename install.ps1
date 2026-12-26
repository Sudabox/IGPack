# =====================================================================
# IGPack - one-line installer (Windows PowerShell)
#
# Usage, one line in PowerShell:
#   irm https://github.com/Sudabox/IGPack/releases/latest/download/install.ps1 | iex
#
# Or double-click IGPack-Install.bat, or right-click this file ->
# "Run with PowerShell".
#
# What it does, in order:
#   1) Finds a working Python 3 that has tkinter. If there is none, it
#      downloads a portable Python 3.12 once (about 22 MB, includes
#      tkinter) into %LOCALAPPDATA%\IGPack and uses that. Nothing is
#      installed on the PC and nothing outside that folder is touched.
#   2) Checks PyMuPDF (pymupdf first, then the old name fitz). Missing ->
#      installs it once into that Python, light first, then full.
#   3) Downloads IGPack.py from the latest release (refreshed on every
#      run, so the newest version always lands here).
#   4) Opens the IGPack window.
#
# Every step is announced before it starts, because the first run takes a
# minute or two. Every failure prints the reason and waits for Enter
# instead of closing silently.
#
# Deliberate: there is no global "Stop" here. python and pip write
# warnings to stderr, and PowerShell turns those into errors that would
# abort the script. So stderr goes to $null and the exit code decides.
# Warnings never stop anything.
#
# All console text is plain English on purpose: Arabic letters come out
# reversed (bidi) in the Windows console and cannot be read there.
# =====================================================================

$ErrorActionPreference = 'Continue'

# Windows PowerShell 5.1 still defaults to old TLS on some PCs; GitHub
# and the PyPI mirror both need TLS 1.2 or newer.
try {
    [Net.ServicePointManager]::SecurityProtocol =
        [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
} catch { }

# ---------------------------------------------------------------------
# Where everything comes from - change only if the account or repo name
# changes.
# ---------------------------------------------------------------------
$RepoOwner = 'Sudabox'
$RepoName  = 'IGPack'
$ReleaseBase = "https://github.com/$RepoOwner/$RepoName/releases/latest/download"
$AppFile    = 'IGPack.py'
$EngineFile = 'cambridge_question_pack.py'
$BatFile    = 'IGPack-Install.bat'

# Portable Python 3.12 with tkinter (python-build-standalone). Pinned to
# one tag on purpose so the link cannot move or break.
$PortableUrl  = 'https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-x86_64-pc-windows-msvc-install_only_stripped.tar.gz'
$PortableSize = 22404750

# ---------------------------------------------------------------------
# 0) Work folder
# Started from a file on disk -> the folder the file sits in.
# Started from a link (irm | iex) -> a fixed folder in the user profile.
# ---------------------------------------------------------------------
if ($PSScriptRoot) { $Work = $PSScriptRoot }
else {
    $base = $env:LOCALAPPDATA
    if (-not $base) { $base = [Environment]::GetFolderPath('LocalApplicationData') }
    if (-not $base) { $base = $env:TEMP }
    $Work = Join-Path $base 'IGPack'
}

if (-not (Test-Path -LiteralPath $Work)) {
    New-Item -ItemType Directory -Path $Work -Force | Out-Null
}

Write-Host ""
Write-Host "IGPack installer" -ForegroundColor Cyan
Write-Host "Work folder: $Work" -ForegroundColor DarkGray

function Pause-BeforeExit {
    if ($Host.Name -eq 'ConsoleHost') { Read-Host "Press Enter to close" | Out-Null }
}

function Stop-WithMessage($msg) {
    Write-Host ""
    Write-Host $msg -ForegroundColor Yellow
    Pause-BeforeExit
    exit 1
}

# ---------------------------------------------------------------------
# 1) Python - use one that already works and has tkinter, otherwise take
# the portable build. Nothing is installed on the PC.
# ---------------------------------------------------------------------

# Looks for a Python 3 on this PC: python on PATH, then py -3.
function Find-Python {
    foreach ($cand in @(@{ Exe = 'python'; Pre = @() }, @{ Exe = 'py'; Pre = @('-3') })) {
        if (-not (Get-Command $cand.Exe -ErrorAction SilentlyContinue)) { continue }
        & $cand.Exe @($cand.Pre + @('-c', 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)')) *> $null
        if ($LASTEXITCODE -eq 0) { return $cand }
    }
    return $null
}

# Runs a python candidate and answers whether tkinter imports in it.
function Test-CandidateTk($cand) {
    & $cand.Exe @($cand.Pre + @('-c', 'import tkinter')) *> $null
    return ($LASTEXITCODE -eq 0)
}

# A usable portable build already unpacked at this path, or $null.
function Get-ExistingPortable([string]$dir) {
    $exe = Join-Path $dir 'python.exe'
    if (-not (Test-Path -LiteralPath $exe)) { return $null }
    $cand = @{ Exe = $exe; Pre = @() }
    & $cand.Exe -c 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)' *> $null
    if ($LASTEXITCODE -eq 0) { return $cand }
    return $null
}

# The portable build unpacks to a "python" folder, so the exe is
# <folder>\python\python.exe.
$PortableDir = Join-Path $Work 'python'

function Get-PortablePython {
    # Deliberate: the old data folder name is kept, so a portable Python
    # that is already there under %LOCALAPPDATA%\PastPack is reused
    # instead of downloading 22 MB again. The app keeps its papers in that
    # same folder, which is why the name is not changed.
    $oldBase = $env:LOCALAPPDATA
    if ($oldBase) {
        $reused = Get-ExistingPortable (Join-Path (Join-Path $oldBase 'PastPack') 'python')
        if ($reused) {
            Write-Host "Using the portable Python already on this PC: $($reused.Exe)" -ForegroundColor DarkGray
            return $reused
        }
    }

    $here = Get-ExistingPortable $PortableDir
    if ($here) { return $here }

    $tar = Get-Command tar.exe -ErrorAction SilentlyContinue
    if (-not $tar) {
        Write-Host ""
        Write-Host "Windows tar.exe was not found, so the portable Python cannot be unpacked here." -ForegroundColor Yellow
        Write-Host "Download this file and extract it into:"
        Write-Host "  $Work"
        Write-Host "  $PortableUrl"
        return $null
    }

    Write-Host ""
    Write-Host "No Python with a window toolkit was found on this PC." -ForegroundColor Yellow
    Write-Host "Downloading a portable Python 3.12 (about 22 MB). This happens once, on the first run only,"
    Write-Host "and it takes a minute or two. Nothing is installed on your PC: it all stays inside"
    Write-Host "  $Work" -ForegroundColor DarkGray
    Write-Host -NoNewline "Downloading portable Python ... "

    $tmpDir = $env:TEMP
    if (-not $tmpDir) { $tmpDir = [System.IO.Path]::GetTempPath() }
    if (-not $tmpDir) { $tmpDir = $Work }
    $tgz = Join-Path $tmpDir 'igpack-python.tar.gz'
    try {
        Invoke-WebRequest -Uri $PortableUrl -OutFile $tgz -UseBasicParsing -ErrorAction Stop
        $size = (Get-Item -LiteralPath $tgz).Length
        Write-Host ("done (" + [math]::Round($size / 1MB, 1) + " MB).") -ForegroundColor Green
        if ($size -lt 1000000) { throw "the downloaded file is too small ($size bytes)" }
    }
    catch {
        Write-Host "failed." -ForegroundColor Yellow
        Write-Host ("Reason: " + $_.Exception.Message) -ForegroundColor DarkGray
        Write-Host "You can download it yourself and extract it into $Work :"
        Write-Host "  $PortableUrl"
        return $null
    }

    Write-Host -NoNewline "Unpacking it (this takes a moment) ... "
    try {
        if (-not (Test-Path -LiteralPath $PortableDir)) {
            New-Item -ItemType Directory -Path $PortableDir -Force | Out-Null
        }
        & tar.exe -xzf $tgz -C $PortableDir --strip-components=1
        if ($LASTEXITCODE -ne 0) { throw "tar exited with code $LASTEXITCODE" }
        Write-Host "done." -ForegroundColor Green
    }
    catch {
        Write-Host "failed." -ForegroundColor Yellow
        Write-Host ("Reason: " + $_.Exception.Message) -ForegroundColor DarkGray
        Write-Host "You can download it yourself and extract it into $Work :"
        Write-Host "  $PortableUrl"
        return $null
    }
    finally {
        Remove-Item -LiteralPath $tgz -Force -ErrorAction SilentlyContinue
    }

    $ready = Get-ExistingPortable $PortableDir
    if (-not $ready) {
        Write-Host "The portable Python was unpacked but python.exe is not there." -ForegroundColor Yellow
        return $null
    }
    Write-Host "Portable Python ready." -ForegroundColor Green
    return $ready
}

$Python = $null
$found = Find-Python
if ($found -and (Test-CandidateTk $found)) {
    $Python = $found
    Write-Host ("Python: " + $Python.Exe + " (has tkinter)") -ForegroundColor DarkGray
}
else {
    if ($found) { Write-Host ("Python found at " + $found.Exe + " but it has no tkinter.") -ForegroundColor DarkGray }
    $Python = Get-PortablePython
    if (-not $Python) {
        Stop-WithMessage @"
No usable Python with tkinter, so the IGPack window cannot open.

Install Python from: https://www.python.org/downloads/windows/
During setup tick the box "tcl/tk and IDLE" and "Add python.exe to PATH",
then run the install line again.
"@
    }
}

# True when the module imports in the chosen Python.
function Test-PythonModule([string]$name) {
    & $Python.Exe @($Python.Pre + @('-c', "import $name")) *> $null
    return ($LASTEXITCODE -eq 0)
}

# pip install. On failure the last lines are shown; warnings never stop
# anything.
function Install-PdfLib([string[]]$pipArgs) {
    $log = & $Python.Exe @($Python.Pre + @('-m', 'pip', 'install', '--disable-pip-version-check') + $pipArgs) 2>&1
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        Write-Host ""
        $log | Select-Object -Last 8 | ForEach-Object { Write-Host ("  " + $_) -ForegroundColor DarkGray }
    }
    return $code
}

# ---------------------------------------------------------------------
# 2) PyMuPDF - the modern name pymupdf first, the old name fitz as backup
# ---------------------------------------------------------------------
Write-Host -NoNewline "Checking PyMuPDF ... "
$pdfModule = $null
foreach ($m in @('pymupdf', 'fitz')) {
    if (Test-PythonModule $m) { $pdfModule = $m; break }
}

if ($pdfModule) {
    Write-Host "found, nothing to download." -ForegroundColor Green
}
else {
    Write-Host "missing, installing it now (this can take a minute) ..." -ForegroundColor Yellow

    Write-Host "  trying the light install ..." -ForegroundColor DarkGray
    Install-PdfLib @('--no-deps', 'pymupdf') | Out-Null
    foreach ($m in @('pymupdf', 'fitz')) {
        if (Test-PythonModule $m) { $pdfModule = $m; break }
    }

    if (-not $pdfModule) {
        Write-Host "  the light install was not enough, doing the full install ..." -ForegroundColor DarkGray
        Install-PdfLib @('pymupdf') | Out-Null
        foreach ($m in @('pymupdf', 'fitz')) {
            if (Test-PythonModule $m) { $pdfModule = $m; break }
        }
    }

    if (-not $pdfModule) {
        Stop-WithMessage @"
Installing PyMuPDF did not finish (network proxy, or an old pip).

Run this yourself, then run the install line again:
    "$($Python.Exe)" -m pip install pymupdf
"@
    }
    Write-Host "PyMuPDF installed." -ForegroundColor Green
}

# ---------------------------------------------------------------------
# 3) tkinter - the window needs it. It was already checked when Python
# was chosen, so this line only reports it.
# ---------------------------------------------------------------------
Write-Host -NoNewline "Checking tkinter ... "
$hasTk = Test-PythonModule 'tkinter'
if ($hasTk) { Write-Host "ok." -ForegroundColor Green } else { Write-Host "missing." -ForegroundColor Yellow }

# ---------------------------------------------------------------------
# 4) Program files, straight from the latest release
# ---------------------------------------------------------------------
# Downloads <ReleaseBase>/<name> to <dest>. Two tries, then either skip
# (optional files) or stop with the reason.
function Get-ReleaseFile([string]$name, [string]$dest, [switch]$Optional) {
    $url = "$ReleaseBase/$name"
    $tmp = "$dest.new"
    Write-Host -NoNewline "Downloading $name ... "
    for ($attempt = 1; $attempt -le 2; $attempt++) {
        try {
            Invoke-WebRequest -Uri $url -OutFile $tmp -UseBasicParsing -ErrorAction Stop
            $size = (Get-Item -LiteralPath $tmp).Length
            if ($size -lt 200) { throw "the downloaded file is too small ($size bytes)" }
            Move-Item -LiteralPath $tmp -Destination $dest -Force
            Write-Host ("done (" + [math]::Round($size / 1KB) + " KB).") -ForegroundColor Green
            return $true
        }
        catch {
            if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
            $reason = $_.Exception.Message
            if ($attempt -lt 2) { Start-Sleep -Seconds 2; continue }
            if ($Optional) {
                Write-Host "not in this release, skipped." -ForegroundColor DarkGray
                return $false
            }
            Stop-WithMessage @"
Downloading $name failed.

Reason: $reason
Link:   $url

If a proxy or firewall is in the way, open the link above in a browser,
save the file into this folder, and run the install line again:
    $Work
"@
        }
    }
    return $false
}

$appPath = Join-Path $Work $AppFile
if (-not (Get-ReleaseFile $AppFile $appPath)) { exit 1 }

# Sanity check: it has to be the IGPack program, not an error page or a
# half-downloaded file.
$appText = ''
try { $appText = ((Get-Content -LiteralPath $appPath -TotalCount 400 -ErrorAction Stop) -join "`n") } catch { }
if ($appText -notmatch 'APP_VERSION') {
    Remove-Item -LiteralPath $appPath -Force -ErrorAction SilentlyContinue
    Stop-WithMessage @"
The file that came down from the release is not the IGPack program.
It was removed again, so nothing broken is left in the folder.

Open this link in a browser to check the release by hand:
    $ReleaseBase/$AppFile
"@
}
$appVersion = '?'
$m = [regex]::Match($appText, 'APP_VERSION\s*=\s*"([^"]+)"')
if ($m.Success) { $appVersion = $m.Groups[1].Value }
Write-Host "IGPack v$appVersion is in: $Work" -ForegroundColor Green

# Optional: a separate engine file. The single-file build carries the
# engine inside IGPack.py, so this only matters for older layouts. It is
# never overwritten when a newer one is already in the folder.
$enginePath = $null
$engineHere = Get-ChildItem -LiteralPath $Work -Filter 'cambridge_question_pack*.py' -File -ErrorAction SilentlyContinue
if ($engineHere) {
    $enginePath = Join-Path $Work $engineHere[0].Name
    Write-Host ("Engine already in this folder: " + $engineHere[0].Name) -ForegroundColor DarkGray
    Write-Host "  IGPack uses that file instead of the engine it carries inside itself." -ForegroundColor DarkGray
}
else {
    $candidate = Join-Path $Work $EngineFile
    if (Get-ReleaseFile $EngineFile $candidate -Optional) { $enginePath = $candidate }
}

# Optional: the double-click installer, kept next to the program for later.
Get-ReleaseFile $BatFile (Join-Path $Work $BatFile) -Optional | Out-Null

# ---------------------------------------------------------------------
# 5) Run
# ---------------------------------------------------------------------
if (-not $hasTk) {
    Stop-WithMessage @"
This Python still has no tkinter, so the IGPack window cannot open.

To fix it by hand (about two minutes):
  1. Download Python from: https://www.python.org/downloads/windows/
  2. Run the installer and choose Modify (or Install).
  3. Tick "tcl/tk and IDLE", then continue.
  4. Run the install line again.
"@
}

Write-Host ""
Write-Host "Opening IGPack ..." -ForegroundColor Green
Push-Location -LiteralPath $Work
& $Python.Exe @($Python.Pre + @($appPath))
$guiCode = $LASTEXITCODE
Pop-Location

if ($null -ne $guiCode -and $guiCode -ne 0) {
    Stop-WithMessage "IGPack closed with error code $guiCode - the message above says why."
}

Write-Host ""
Write-Host "IGPack is ready. Next time, open IGPack.py in $Work, or run the install line again." -ForegroundColor Green
