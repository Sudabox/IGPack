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
#    1) Finds Python 3. If it is missing it installs it with winget.
#    2) Checks PyMuPDF (import pymupdf first, then the old import fitz).
#       Missing -> installs it once, light first then full.
#    3) Checks tkinter, which the window needs. Missing -> installs Python
#       with winget (that build includes tcl/tk) and uses the new Python.
#       If winget is not there either, it says exactly what to click and
#       offers to run the engine in this console instead.
#    4) Downloads the GUI (refreshed every run), the .bat, and the engine
#       (an existing engine file is never overwritten).
#    5) Opens the window, or runs the console engine.
#
#  Nothing to install by hand: every install step is announced before it
#  starts, because each one takes a minute or so.
#
#  Deliberate: there is no global "Stop" here. python, pip and winget write
#  progress and warnings to stderr, and PowerShell turns those into errors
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
$PyWingetId = 'Python.Python.3.12'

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
# 1) Python
# ---------------------------------------------------------------------

# Bring PATH up to date inside this session, so a Python that was just
# installed can be found without closing the window.
function Update-SessionPath {
    $machine = [Environment]::GetEnvironmentVariable('Path', 'Machine')
    $user    = [Environment]::GetEnvironmentVariable('Path', 'User')
    $parts = @()
    if ($machine) { $parts += $machine }
    if ($user)    { $parts += $user }
    if ($parts.Count -gt 0) { $env:Path = ($parts -join ';') }
}

# The exact place winget puts Python when it installs it for this user.
function Find-FreshPython {
    $paths = @()
    if ($env:LOCALAPPDATA) {
        $paths += (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python312\python.exe')
        $paths += (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe')
    }
    foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ($base) {
            $paths += (Join-Path $base 'Python312\python.exe')
            $paths += (Join-Path $base 'Python313\python.exe')
        }
    }
    foreach ($p in $paths) {
        if ($p -and (Test-Path -LiteralPath $p)) { return @{ Exe = $p; Pre = @() } }
    }
    return $null
}

# Looks for a working Python 3: python on PATH, then py -3, then the
# install locations winget uses.
function Find-Python {
    foreach ($cand in @(@{ Exe = 'python'; Pre = @() }, @{ Exe = 'py'; Pre = @('-3') })) {
        if (-not (Get-Command $cand.Exe -ErrorAction SilentlyContinue)) { continue }
        & $cand.Exe @($cand.Pre + @('-c', 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)')) *> $null
        if ($LASTEXITCODE -eq 0) { return $cand }
    }
    $fresh = Find-FreshPython
    if ($fresh) {
        & $fresh.Exe @('-c', 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)') *> $null
        if ($LASTEXITCODE -eq 0) { return $fresh }
    }
    return $null
}

function Test-Winget {
    return [bool](Get-Command winget -ErrorAction SilentlyContinue)
}

# Installs Python with winget. Always announced first: it takes a minute.
function Install-PythonWinget([string]$why) {
    if (-not (Test-Winget)) { return $false }
    Write-Host ""
    Write-Host $why -ForegroundColor Yellow
    Write-Host "Installing Python 3.12 with winget. This takes about a minute, please wait ..." -ForegroundColor Yellow
    & winget install -e --id $PyWingetId --accept-package-agreements --accept-source-agreements --silent *> $null
    $code = $LASTEXITCODE
    Update-SessionPath
    Write-Host "winget finished (exit code $code)." -ForegroundColor DarkGray
    return $true
}

$Python = Find-Python

if (-not $Python) {
    if (Test-Winget) {
        Install-PythonWinget "Python was not found on this PC, so it has to be installed first." | Out-Null
        $Python = Find-Python
    }
    if (-not $Python) {
        Stop-WithMessage @"
Python 3 was not found, and it could not be installed automatically.

Install it by hand from: https://www.python.org/downloads/windows/
During setup tick the box: "Add python.exe to PATH"
Then run the install line again.
"@
    }
    Write-Host ("Python is ready: " + $Python.Exe) -ForegroundColor Green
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
# 3) tkinter - the window needs it. It is missing on Windows Python
#    builds installed without "tcl/tk and IDLE". Fix: install the winget
#    Python build, which always includes tcl/tk, and use that Python.
# ---------------------------------------------------------------------
Write-Host -NoNewline "Checking tkinter ... "
$hasTk = Test-PythonModule 'tkinter'
if ($hasTk) { Write-Host "ok." -ForegroundColor Green }
else {
    Write-Host "missing." -ForegroundColor Yellow
    if (Test-Winget) {
        Install-PythonWinget "The window needs tkinter. Installing the winget Python build, which includes tcl/tk." | Out-Null
        $fresh = Find-FreshPython
        if ($fresh) {
            $Python = $fresh
            Write-Host ("Switching to: " + $Python.Exe) -ForegroundColor DarkGray
        }
        Write-Host -NoNewline "Checking tkinter again ... "
        $hasTk = Test-PythonModule 'tkinter'
        if ($hasTk) { Write-Host "ok." -ForegroundColor Green } else { Write-Host "still missing." -ForegroundColor Yellow }
    }
}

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
