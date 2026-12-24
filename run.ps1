# =====================================================================
#  Cambridge Question Pack — المشغّل السريع
#
#  الاستخدام من لينك (سطر واحد في PowerShell):
#    irm https://raw.githubusercontent.com/Sudabox/cambridge-paper-pack/main/run.ps1 | iex
#
#  أو من ملف على الجهاز: كليك يمين -> Run with PowerShell
#
#  اللي بيعمله بالترتيب:
#    1) يدوّر على بايثون 3 (python أو py -3)
#    2) يشوف PyMuPDF مسطّبة ولا لأ  (python -c "import fitz")
#       مسطّبة -> بيعدّي على طول من غير أي تنزيل
#       مش مسطّبة -> بيسطّبها مرة واحدة بس
#    3) ينزّل الواجهة والسكربت الأصلي والـbat لو مش موجودين
#    4) يفتح الواجهة، ولو حصل خطأ بيستنى ضغطة زرار قبل ما يقفل
# =====================================================================

$ErrorActionPreference = 'Stop'

# عشان العربي يطلع صح في الكونسول
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# ---------------------------------------------------------------------
# مكان الريبو — بيتغيّر لو اتغيّر اسم الحساب أو الريبو
# ---------------------------------------------------------------------
$RepoRaw = 'https://raw.githubusercontent.com/Sudabox/cambridge-paper-pack/main'
$GuiFile = 'cambridge_pack_gui.py'
$EngineFile = 'cambridge_question_pack.py'
$BatFile = 'Run-Cambridge-Pack.bat'

# ---------------------------------------------------------------------
# 0) فولدر الشغل
#    لو الملف بيتشغّل من على الجهاز: الفولدر اللي هو فيه
#    لو جاي من لينك (irm | iex): فولدر ثابت في حساب المستخدم
# ---------------------------------------------------------------------
if ($PSScriptRoot) { $Work = $PSScriptRoot }
else { $Work = Join-Path $env:LOCALAPPDATA 'CambridgePack' }

if (-not (Test-Path -LiteralPath $Work)) {
    New-Item -ItemType Directory -Path $Work -Force | Out-Null
}

Write-Host ""
Write-Host "فولدر الشغل: $Work" -ForegroundColor DarkGray

function Stop-WithMessage($msg) {
    Write-Host ""
    Write-Host $msg -ForegroundColor Yellow
    if ($Host.Name -eq 'ConsoleHost') { Read-Host "اضغط Enter للخروج" | Out-Null }
    exit 1
}

# ---------------------------------------------------------------------
# 1) بايثون — بندوّر على python ثم py -3 ونتأكد إنه فعلاً 3 وبيشتغل
# ---------------------------------------------------------------------
$Python = $null
foreach ($cand in @(@{ Exe = 'python'; Pre = @() }, @{ Exe = 'py'; Pre = @('-3') })) {
    if (-not (Get-Command $cand.Exe -ErrorAction SilentlyContinue)) { continue }
    $argv = @($cand.Pre) + @('-c', 'import sys; sys.exit(0 if sys.version_info[0] >= 3 else 1)')
    try { & $cand.Exe @argv *> $null } catch { continue }
    if ($LASTEXITCODE -eq 0) { $Python = $cand; break }
}

if (-not $Python) {
    Stop-WithMessage @"
بايثون مش موجود على الجهاز (أو مش على الـPATH).

نزّله من: https://www.python.org/downloads/windows/
ووقت التسطيب علّم على الخيار: Add python.exe to PATH
وبعد كده شغّل السطر ده تاني.
"@
}

# ---------------------------------------------------------------------
# 2) PyMuPDF — لو موجودة بنكمّل على طول، لو لأ بنسطّبها مرة واحدة
# ---------------------------------------------------------------------
Write-Host -NoNewline "بختبر PyMuPDF ... "
& $Python.Exe @($Python.Pre + @('-c', 'import fitz')) *> $null
if ($LASTEXITCODE -eq 0) {
    Write-Host "موجودة، مفيش داعي لتنزيل حاجة." -ForegroundColor Green
}
else {
    Write-Host "مش موجودة، هسطّبها مرة واحدة بس ..." -ForegroundColor Yellow
    & $Python.Exe @($Python.Pre + @('-m', 'pip', 'install', '--disable-pip-version-check', '--no-deps', 'pymupdf'))
    & $Python.Exe @($Python.Pre + @('-c', 'import fitz')) *> $null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "النسخة الخفيفة مش كفاية، بنسطّبها بالكامل ..." -ForegroundColor Yellow
        & $Python.Exe @($Python.Pre + @('-m', 'pip', 'install', '--disable-pip-version-check', 'pymupdf'))
        & $Python.Exe @($Python.Pre + @('-c', 'import fitz')) *> $null
    }
    if ($LASTEXITCODE -ne 0) {
        Stop-WithMessage @"
تسطيب PyMuPDF مكمّلش (ممكن النت ورا بروكسي أو الـpip قديم).
شغّل السطر ده بنفسك وبعد كده جرّب تاني:
    python -m pip install pymupdf
"@
    }
    Write-Host "PyMuPDF اتسطّبت." -ForegroundColor Green
}

# ---------------------------------------------------------------------
# 3) ملفات البرنامج — بتتنزّل مرة واحدة بس
# ---------------------------------------------------------------------
function Get-RepoFile($name) {
    $dest = Join-Path $Work $name
    if (Test-Path -LiteralPath $dest) { return }
    Write-Host -NoNewline "بنزّل $name ... "
    try {
        Invoke-WebRequest -Uri "$RepoRaw/$name" -OutFile $dest -UseBasicParsing
    }
    catch {
        Stop-WithMessage "تنزيل $name فشل: $($_.Exception.Message)"
    }
    Write-Host "تم." -ForegroundColor Green
}

Get-RepoFile $GuiFile
Get-RepoFile $BatFile

# السكربت الأصلي v6.9 — لو فيه نسخة موجودة أصلاً (بأي اسم فيه رقم نسخة)
# مش بننزّل حاجة، عشان منغطّيش على نسخة أحدث عنده
$engine = Get-ChildItem -LiteralPath $Work -Filter 'cambridge_question_pack*.py' -File -ErrorAction SilentlyContinue
if (-not $engine) {
    Get-RepoFile $EngineFile
    $engine = Get-ChildItem -LiteralPath $Work -Filter 'cambridge_question_pack*.py' -File -ErrorAction SilentlyContinue
}
if (-not $engine) {
    Stop-WithMessage @"
مش لاقي السكربت الأصلي (cambridge_question_pack*.py) في الفولدر ده:
    $Work
جرّب تشغّل السطر تاني، ولو المشكلة فضلت نزّل الملف من الريبو وحطّه جنب الواجهة.
"@
}
Write-Host ("المحرّك: " + $engine[0].Name) -ForegroundColor DarkGray

# ---------------------------------------------------------------------
# 4) التشغيل
# ---------------------------------------------------------------------
Write-Host "بفتح الواجهة ..." -ForegroundColor Green
try {
    & $Python.Exe @($Python.Pre + @((Join-Path $Work $GuiFile)))
}
catch {
    Stop-WithMessage "حصل خطأ وانا بشغّل الواجهة:`n$($_.Exception.Message)"
}

if ($LASTEXITCODE -ne $null -and $LASTEXITCODE -ne 0) {
    Stop-WithMessage "الواجهة قفلت بكود خطأ $LASTEXITCODE — شوف الرسالة اللي فوق."
}
