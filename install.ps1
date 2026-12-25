# =====================================================================
#  PastPack - one-line launcher (Windows PowerShell)
#
#  Usage from a link (one line in PowerShell):
#    irm https://is.gd/pastpack | iex
#  Fallback, the same file on its direct URL:
#    irm https://raw.githubusercontent.com/Sudabox/cambridge-paper-pack/main/run.ps1 | iex
#
#  Or from a file on disk: right-click -> Run with PowerShell
#
#  What it does, in order:
#    1) Finds a working Python 3 that also has tkinter. If there is none,
#       it downloads a portable Python 3.12 once (about 22 MB, includes
#       tkinter) into %LOCALAPPDATA%\PastPack and uses that. Nothing is
#       installed on the PC and nothing outside that folder is touched.
#    2) Checks PyMuPDF (import pymupdf first, then the old import fitz).
#       Missing -> installs it once into that Python, light first then full.
#    3) Downloads the GUI (refreshed every run), the .bat, and the engine.
#       (an existing engine file is never overwritten).
#    4) Opens the window, or runs the engine in this console if tkinter
#       could not be made available.
#
#  Nothing to install by hand: every install step is announced before it
#  starts, because each one takes a minute or so.
#
#  Deliberate: there is no global "Stop" here. python and pip write
#  warnings to stderr, and PowerShell turns those into errors
#  that would abort the script. So stderr goes to $null and the exit code
#  decides. Warnings never stop anything.
#
#  All console text is plain English on purpose: Arabic letters come out
#  reversed (bidi) in the Windows console and cannot be read there.
# =====================================================================

$ErrorActionPreference = 'Continue'

# ---------------------------------------------------------------------
# Repo location - change only if the account or repo name changes
# ---------------------------------------------------------------------
$RepoRaw    = 'https://raw.githubusercontent.com/Sudabox/cambridge-paper-pack/main'
$GuiFile    = 'cambridge_pack_gui.py'
$EngineFile = 'cambridge_question_pack.py'
$BatFile    = 'Run-Cambridge-Pack.bat'
# Portable Python 3.12 with tkinter (python-build-standalone). Pinned to one
# tag on purpose so the link cannot move or break.
$PortableUrl  = 'https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-x86_64-pc-windows-msvc-install_only_stripped.tar.gz'
$PortableSize = 22404750

# ---------------------------------------------------------------------
# 0) Work folder
#    Started from a file on disk -> the folder the file sits in.
#    Started from a link (irm | iex) -> a fixed folder in the user profile.
# ---------------------------------------------------------------------
if ($PSScriptRoot) { $Work = $PSScriptRoot }
else { $Work = Join-Path $env:LOCALAPPDATA 'PastPack' }

if (-not (Test-Path -LiteralPath $Work)) {
    New-Item -ItemType Directory -Path $Work -Force | Out-Null
}

Write-Host ""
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
#    the portable build. Nothing is installed on the PC.
# ---------------------------------------------------------------------

# True when the module imports. Warnings on stderr do not matter: exit code only.
function Test-PythonModuleExe([string]$exe, [string]$name) {
    & $exe -c "import $name" *> $null
    return ($LASTEXITCODE -eq 0)
}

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

# The portable build lives here. Its archive unpacks to a "python" folder,
# so this is <PastPack>\python\python.exe.
$PortableDir = Join-Path $Work 'python'
$PortableExe = Join-Path $PortableDir 'python.exe'

function Get-PortablePython {
    if (Test-Path -LiteralPath $PortableExe) {
        $cand = @{ Exe = $PortableExe; Pre = @() }
        & $cand.Exe -c 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)' *> $null
        if ($LASTEXITCODE -eq 0) { return $cand }
    }

    $tar = Get-Command tar.exe -ErrorAction SilentlyContinue
    if (-not $tar) {
        Write-Host ""
        Write-Host "Windows tar.exe was not found, so the portable Python cannot be unpacked here." -ForegroundColor Yellow
        Write-Host "Download this file and extract it into:"
        Write-Host "    $Work"
        Write-Host $PortableUrl
        return $null
    }

    Write-Host ""
    Write-Host "No Python with a window toolkit was found on this PC." -ForegroundColor Yellow
    Write-Host "Downloading a portable Python 3.12 (about 22 MB). This happens once, first run only,"
    Write-Host "and it takes a minute or two. Nothing is installed on your PC: it all stays inside"
    Write-Host "    $Work" -ForegroundColor DarkGray
    Write-Host -NoNewline "Downloading portable Python ... "

    $tmpDir = $env:TEMP
    if (-not $tmpDir) { $tmpDir = [System.IO.Path]::GetTempPath() }
    if (-not $tmpDir) { $tmpDir = $Work }
    $tgz = Join-Path $tmpDir 'pastpack-python.tar.gz'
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
        Write-Host $PortableUrl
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
        Write-Host $PortableUrl
        return $null
    }
    finally {
        Remove-Item -LiteralPath $tgz -Force -ErrorAction SilentlyContinue
    }

    if (-not (Test-Path -LiteralPath $PortableExe)) {
        Write-Host "The portable Python was unpacked but python.exe is not there." -ForegroundColor Yellow
        return $null
    }
    Write-Host "Portable Python ready." -ForegroundColor Green
    return @{ Exe = $PortableExe; Pre = @() }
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
        Write-Host ""
        Write-Host "No usable Python with tkinter, so the window cannot open." -ForegroundColor Yellow
        Write-Host "Install Python from: https://www.python.org/downloads/windows/"
        Write-Host "During setup tick the box: 'tcl/tk and IDLE' and 'Add python.exe to PATH',"
        Write-Host "then run the install line again."
        Pause-BeforeExit
        exit 1
    }
}

# True when the module imports. Warnings on stderr do not matter: exit code only.
function Test-PythonModule([string]$name) {
    & $Python.Exe @($Python.Pre + @('-c', "import $name")) *> $null
    return ($LASTEXITCODE -eq 0)
}

# pip install. On failure the last lines are shown; warnings never stop anything.
function Install-PdfLib([string[]]$pipArgs) {
    $log = & $Python.Exe @($Python.Pre + @('-m', 'pip', 'install', '--disable-pip-version-check') + $pipArgs) 2>&1
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        Write-Host ""
        $log | Select-Object -Last 8 | ForEach-Object { Write-Host ("    " + $_) -ForegroundColor DarkGray }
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

    # First the small package on its own
    Write-Host "  trying the light install ..." -ForegroundColor DarkGray
    Install-PdfLib @('--no-deps', 'pymupdf') | Out-Null
    foreach ($m in @('pymupdf', 'fitz')) {
        if (Test-PythonModule $m) { $pdfModule = $m; break }
    }

    # Still missing -> full install with its dependencies
    if (-not $pdfModule) {
        Write-Host "  light install was not enough, doing the full install ..." -ForegroundColor DarkGray
        Install-PdfLib @('pymupdf') | Out-Null
        foreach ($m in @('pymupdf', 'fitz')) {
            if (Test-PythonModule $m) { $pdfModule = $m; break }
        }
    }

    if (-not $pdfModule) {
        Stop-WithMessage @"
Installing PyMuPDF did not finish (network proxy, or an old pip).

Run this yourself, then try the install line again:
    python -m pip install pymupdf
"@
    }
    Write-Host "PyMuPDF installed." -ForegroundColor Green
}

# ---------------------------------------------------------------------
# 3) tkinter - the window needs it. It is checked before Python is chosen,
#    so reaching this point with no tkinter means the portable build also
#    failed to provide it; step 4 then offers the console engine.
# ---------------------------------------------------------------------
Write-Host -NoNewline "Checking tkinter ... "
$hasTk = Test-PythonModule 'tkinter'
if ($hasTk) { Write-Host "ok." -ForegroundColor Green } else { Write-Host "missing." -ForegroundColor Yellow }

# ---------------------------------------------------------------------
# 4) Program files - downloaded once, except the GUI which is refreshed
# ---------------------------------------------------------------------
function Get-RepoFile($name, [switch]$Refresh) {
    $dest = Join-Path $Work $name
    if ((Test-Path -LiteralPath $dest) -and -not $Refresh) { return }
    $tmp = "$dest.new"
    Write-Host -NoNewline "Downloading $name ... "
    try {
        Invoke-WebRequest -Uri "$RepoRaw/$name" -OutFile $tmp -UseBasicParsing -ErrorAction Stop
        Move-Item -LiteralPath $tmp -Destination $dest -Force
        Write-Host "done." -ForegroundColor Green
    }
    catch {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
        if (Test-Path -LiteralPath $dest) {
            Write-Host "could not refresh (network?) - using the copy already here." -ForegroundColor Yellow
        }
        else {
            Stop-WithMessage "Downloading $name failed: $($_.Exception.Message)"
        }
    }
}

# The GUI is refreshed every run (small file). The .bat and the engine are
# not touched when they are already there.
Get-RepoFile $GuiFile -Refresh
Get-RepoFile $BatFile

# The engine: if any cambridge_question_pack*.py is already here (any version
# in the name) nothing is downloaded, so a newer local copy is never replaced.
$engine = Get-ChildItem -LiteralPath $Work -Filter 'cambridge_question_pack*.py' -File -ErrorAction SilentlyContinue
if (-not $engine) {
    Get-RepoFile $EngineFile
    $engine = Get-ChildItem -LiteralPath $Work -Filter 'cambridge_question_pack*.py' -File -ErrorAction SilentlyContinue
}
if (-not $engine) {
    Stop-WithMessage @"
The engine (cambridge_question_pack*.py) is not in this folder:
    $Work
Run the install line again, or download the file from the repo and put it
next to the GUI.
"@
}
$enginePath = Join-Path $Work $engine[0].Name
Write-Host ("Engine: " + $engine[0].Name) -ForegroundColor DarkGray

# ---------------------------------------------------------------------
# 5) Run - the window when tkinter is there, the console engine when not
# ---------------------------------------------------------------------
if (-not $hasTk) {
    Write-Host ""
    Write-Host "This Python still has no tkinter, so the PastPack window cannot open." -ForegroundColor Yellow
    Write-Host "To fix it by hand (about two minutes):"
    Write-Host "  1. Download Python from: https://www.python.org/downloads/windows/"
    Write-Host "  2. Run the installer and choose Modify (or Install)."
    Write-Host "  3. Tick 'tcl/tk and IDLE', then continue."
    Write-Host "  4. Run the install line again."
    Write-Host ""
    Write-Host "Meanwhile the engine can run right here in this console, without a window."
    $answer = Read-Host "Run the engine in this console now? [Y/N]"
    if ($answer -match '^\s*(y|yes)\s*$') {
        Write-Host ""
        Write-Host ("Running the engine: " + $engine[0].Name) -ForegroundColor Green
        Push-Location -LiteralPath $Work
        & $Python.Exe @($Python.Pre + @($enginePath))
        $engCode = $LASTEXITCODE
        Pop-Location
        Write-Host ""
        if ($null -eq $engCode -or $engCode -eq 0) {
            Write-Host "Engine finished." -ForegroundColor Green
            $engCode = 0
        }
        else {
            Write-Host "Engine exited with code $engCode." -ForegroundColor Yellow
        }
        Pause-BeforeExit
        exit $engCode
    }
    Write-Host ""
    Write-Host "Without tkinter there is nothing to open. Add tcl/tk, then run the line again." -ForegroundColor Yellow
    Pause-BeforeExit
    exit 1
}

Write-Host "Opening the PastPack window ..." -ForegroundColor Green
Push-Location -LiteralPath $Work
& $Python.Exe @($Python.Pre + @((Join-Path $Work $GuiFile)))
$guiCode = $LASTEXITCODE
Pop-Location

if ($null -ne $guiCode -and $guiCode -ne 0) {
    Stop-WithMessage "The window closed with error code $guiCode - see the message above."
}
