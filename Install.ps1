<#
VDOT / MUTCD 11th Ed. Traffic Sign Library - Offline Installer (Python + VBA)

Copies Vdot_MUTCD_sign_library.py, Vdot_MUTCD_sign_library.mvba, VBA sources,
reference assets, and offline Python libraries (PyQt5) to a per-user folder and
registers the Python script in the Python Manager list (Utilities > Python) of
MicroStation 2026 and OpenRoads Designer 2025. No administrator rights needed.

Run Install.cmd, or:
    powershell -NoProfile -ExecutionPolicy Bypass -File Install.ps1 [-Uninstall] [-ForceBundleLibs]
#>
[CmdletBinding()]
param(
    [switch]$Uninstall,
    [switch]$ForceBundleLibs,
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Vdot_MUTCD_sign_library'),
    [string]$PrefsRoot = (Join-Path $env:LOCALAPPDATA 'Bentley')
)

$ErrorActionPreference = 'Stop'
$ScriptName = 'Vdot_MUTCD_sign_library.py'
$VbaFileName = 'Vdot_MUTCD_sign_library.mvba'
$Cel2dFileName = 'VDOT_MUTCD_Sign_Library_2D.cel'
$Cel3dFileName = 'VDOT_MUTCD_Sign_Library_3D.cel'
$ExtraFiles = @($VbaFileName, $Cel2dFileName, $Cel3dFileName, 'requirements.txt', 'VDOT_MUTCD_Sign_Library_Contact_Sheet.pdf')
$ExtraDirs = @('SignLibrary_VBA', 'assets')
$LibDir = Join-Path $InstallDir 'lib'
$PyVar = 'MS_USERADDEDPYTHONSCRIPTS'
$VbaDirVar = 'MS_VBASEARCHDIRECTORIES'
$VbaAutoVar = 'MS_VBAAUTOLOADPROJECTS'
$CellDirVar = 'MS_CELL'
$CellListVar = 'MS_CELLLIST'
$VbaProjectName = 'Vdot_MUTCD_sign_library'
$PythonRoot = 'C:\ProgramData\Bentley\PowerPlatformPython\python'

$Products = @(
    @{ Name = 'MicroStation 2026';        Folder = 'MicroStation';      Version = '26.*'; Process = 'microstation' },
    @{ Name = 'OpenRoads Designer 2025'; Folder = 'OpenRoadsDesigner'; Version = '25.*'; Process = 'OpenRoadsDesigner' }
)

$Target = Join-Path $InstallDir $ScriptName
$TargetEntry = $Target.Replace('\', '/')
$VbaDirEntry = $InstallDir.Replace('\', '/').TrimEnd('/') + '/'
$Cel2dEntry = (Join-Path $InstallDir $Cel2dFileName).Replace('\', '/')
$Cel3dEntry = (Join-Path $InstallDir $Cel3dFileName).Replace('\', '/')
$Utf8Bom = New-Object System.Text.UTF8Encoding($true)

function Test-UcfEntry([string]$Line, [string]$VarName, [string]$ExpectedVal) {
    $pat = '^\s*' + [regex]::Escape($VarName) + '\s*([=>])\s*(.*?)\s*$'
    $match = [regex]::Match($Line, $pat)
    return $match.Success -and ($match.Groups[2].Value.Replace('\', '/') -ieq $ExpectedVal)
}

function Get-PrefsFiles($Product) {
    $root = Join-Path $PrefsRoot $Product.Folder
    if (-not (Test-Path $root)) { return @() }
    return @(Get-ChildItem $root -Directory -Filter $Product.Version |
        ForEach-Object { Join-Path $_.FullName 'prefs\Personal.ucf' } |
        Where-Object { Test-Path $_ })
}

function Backup-Prefs([string]$Path) {
    $backup = "$Path.before-vdot-sign-library"
    if (-not (Test-Path $backup)) { Copy-Item $Path $backup }
}

function Add-UcfEntry([string]$Path, [string]$VarName, [string]$Value, [string]$AppendOp = '>') {
    $pat = '^\s*' + [regex]::Escape($VarName) + '\s*([=>])\s*(.*?)\s*$'
    $lines = [System.Collections.Generic.List[string]]([System.IO.File]::ReadAllLines($Path))
    foreach ($line in $lines) { if (Test-UcfEntry $line $VarName $Value) { return 'already listed' } }
    $last = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match $pat) { $last = $i } }
    Backup-Prefs $Path
    if ($last -ge 0) {
        $lines.Insert($last + 1, "$VarName > $Value")
    } else {
        $lines.Add("$VarName $AppendOp $Value")
    }
    [System.IO.File]::WriteAllLines($Path, $lines, $Utf8Bom)
    return 'added'
}

function Remove-UcfEntry([string]$Path, [string]$VarName, [string]$Value, [bool]$PromoteFirstToEquals = $false) {
    $pat = '^\s*' + [regex]::Escape($VarName) + '\s*([=>])\s*(.*?)\s*$'
    $lines = [System.IO.File]::ReadAllLines($Path)
    $kept = [System.Collections.Generic.List[string]]@($lines | Where-Object { -not (Test-UcfEntry $_ $VarName $Value) })
    if ($kept.Count -eq $lines.Count) { return 'not listed' }
    if ($PromoteFirstToEquals) {
        $first = -1
        $hasAssignment = $false
        for ($i = 0; $i -lt $kept.Count; $i++) {
            $match = [regex]::Match($kept[$i], $pat)
            if (-not $match.Success) { continue }
            if ($first -lt 0) { $first = $i }
            if ($match.Groups[1].Value -eq '=') { $hasAssignment = $true }
        }
        if ($first -ge 0 -and -not $hasAssignment) {
            $kept[$first] = [regex]::Replace($kept[$first], '^(\s*' + [regex]::Escape($VarName) + '\s*)>', '$1=')
        }
    }
    Backup-Prefs $Path
    [System.IO.File]::WriteAllLines($Path, $kept, $Utf8Bom)
    return 'removed'
}

Write-Host ''
Write-Host 'VDOT / MUTCD 11th Ed. Traffic Sign Library (Python + VBA)' -ForegroundColor Cyan
Write-Host ('  ' + $(if ($Uninstall) { 'Uninstalling' } else { 'Installing' }) + " for user $env:USERNAME")
Write-Host ''
$problems = 0

if (-not $Uninstall) {
    $source = Join-Path $PSScriptRoot $ScriptName
    if (-not (Test-Path $source)) {
        Write-Host "ERROR: $ScriptName was not found beside the installer." -ForegroundColor Red
        Write-Host '       Extract the full repository/zip to a folder first, then run Install.cmd.'
        exit 1
    }

    New-Item $InstallDir -ItemType Directory -Force | Out-Null
    foreach ($dir in (Join-Path $InstallDir '__pycache__')) {
        if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
    }

    Copy-Item $source $Target -Force
    Write-Host "Copied Python tool to:  $Target"

    foreach ($name in $ExtraFiles) {
        $file = Join-Path $PSScriptRoot $name
        if (Test-Path $file) {
            Copy-Item $file (Join-Path $InstallDir $name) -Force
            if ($name -eq $VbaFileName) {
                Write-Host "Copied VBA edition to:  $(Join-Path $InstallDir $name)"
            } elseif ($name -eq $Cel2dFileName -or $name -eq $Cel3dFileName) {
                Write-Host "Copied Cell Library to: $(Join-Path $InstallDir $name)"
            }
        }
    }

    foreach ($dName in $ExtraDirs) {
        $srcDir = Join-Path $PSScriptRoot $dName
        $dstDir = Join-Path $InstallDir $dName
        if (Test-Path $srcDir) {
            if (Test-Path $dstDir) { Remove-Item $dstDir -Recurse -Force }
            Copy-Item $srcDir $dstDir -Recurse -Force
            Write-Host "Copied folder:          $dstDir"
        }
    }

    # Locate Bentley PowerPlatform Python (preferred) or system Python
    $python = Join-Path $PythonRoot 'python.exe'
    if (-not (Test-Path $python)) {
        $sysPy = Get-Command python -ErrorAction SilentlyContinue
        if ($sysPy) {
            $python = $sysPy.Source
            Write-Host "Using system Python:    $python" -ForegroundColor Yellow
        } else {
            $python = $null
            $problems++
            Write-Host 'WARNING: Bentley PowerPlatform Python was not found at' -ForegroundColor Yellow
            Write-Host "         $PythonRoot" -ForegroundColor Yellow
            Write-Host '         Install MicroStation 2026 / OpenRoads Designer 2025, or use the VBA edition.'
        }
    } else {
        Write-Host "Found Bentley Python:   $python"
    }

    if ($python) {
        $ErrorActionPreference = 'Continue'
        & $python -c 'import PyQt5.QtWidgets' 2>$null
        $hasPyQt5 = ($LASTEXITCODE -eq 0)

        $wheelsDir = Join-Path $PSScriptRoot 'wheels'
        if ($hasPyQt5 -and -not $ForceBundleLibs) {
            Write-Host 'PyQt5 library:          already installed in Bentley Python (ready).' -ForegroundColor Green
        } else {
            if (Test-Path $LibDir) { Remove-Item $LibDir -Recurse -Force }
            New-Item $LibDir -ItemType Directory -Force | Out-Null
            if ((Test-Path $wheelsDir) -and (Get-ChildItem $wheelsDir -Filter '*.whl' -ErrorAction SilentlyContinue)) {
                Write-Host "Installing bundled offline Python libraries (PyQt5) into: $LibDir"
                & $python -m pip install --no-index --find-links $wheelsDir --target $LibDir --upgrade PyQt5 2>&1 | Select-Object -Last 6
            } else {
                Write-Host "Installing Python libraries from requirements.txt into: $LibDir"
                & $python -m pip install --target $LibDir -r (Join-Path $InstallDir 'requirements.txt') 2>&1 | Select-Object -Last 6
            }
            if ($LASTEXITCODE -eq 0) {
                Write-Host 'PyQt5 library:          installed to bundled lib folder.' -ForegroundColor Green
            } else {
                $problems++
                Write-Host 'WARNING: Could not install PyQt5 into lib folder.' -ForegroundColor Yellow
            }
        }

        # Self-test: import PyQt5 + syntax-check & compile Vdot_MUTCD_sign_library.py
        $selfTest = "import sys, py_compile; sys.path.append(r'$LibDir'); " +
                    "import PyQt5.QtCore, PyQt5.QtWidgets; " +
                    "py_compile.compile(r'$Target', doraise=True); " +
                    "print('PyQt5 ' + PyQt5.QtCore.PYQT_VERSION_STR + ' / Qt ' + PyQt5.QtCore.QT_VERSION_STR)"
        $testOut = & $python -c $selfTest 2>$null
        if ($LASTEXITCODE -eq 0) {
            Write-Host "Self-test:              passed ($testOut)." -ForegroundColor Green
        } else {
            $problems++
            Write-Host 'ERROR: Self-test failed (Python syntax or PyQt5 import error).' -ForegroundColor Red
        }

        foreach ($dir in Get-ChildItem $InstallDir -Recurse -Directory -Filter __pycache__ -ErrorAction SilentlyContinue) {
            Remove-Item $dir.FullName -Recurse -Force
        }
        $ErrorActionPreference = 'Stop'
    }
}

Write-Host ''
$registered = 0
foreach ($product in $Products) {
    $files = Get-PrefsFiles $product
    if ($files.Count -eq 0) {
        Write-Host ("  {0,-26} not found for this user (start the product once, then run again)" -f $product.Name)
        continue
    }
    if (Get-Process -Name $product.Process -ErrorAction SilentlyContinue) {
        $problems++
        Write-Host ("  {0,-26} is RUNNING - skipped Personal.ucf update. Close it and re-run Install.cmd to auto-register." -f $product.Name) -ForegroundColor Yellow
        continue
    }
    foreach ($file in $files) {
        try {
            if ($Uninstall) {
                $rPy    = Remove-UcfEntry $file $PyVar $TargetEntry $true
                $rVbaD  = Remove-UcfEntry $file $VbaDirVar $VbaDirEntry $false
                $rVbaA  = Remove-UcfEntry $file $VbaAutoVar $VbaProjectName $false
                $rCelD  = Remove-UcfEntry $file $CellDirVar $VbaDirEntry $false
                $rCel2  = Remove-UcfEntry $file $CellListVar $Cel2dEntry $false
                $rCel3  = Remove-UcfEntry $file $CellListVar $Cel3dEntry $false
            } else {
                $rPy    = Add-UcfEntry $file $PyVar $TargetEntry '='
                $rVbaD  = Add-UcfEntry $file $VbaDirVar $VbaDirEntry '>'
                $rVbaA  = Add-UcfEntry $file $VbaAutoVar $VbaProjectName '>'
                $rCelD  = Add-UcfEntry $file $CellDirVar $VbaDirEntry '>'
                $rCel2  = Add-UcfEntry $file $CellListVar $Cel2dEntry '>'
                $rCel3  = Add-UcfEntry $file $CellListVar $Cel3dEntry '>'
                $registered++
            }
            Write-Host ("  {0,-26} Python: {1} | VBA: {2} | Cell Libraries: {3}" -f $product.Name, $rPy, $rVbaA, $rCel2) -ForegroundColor Green
        } catch {
            $problems++
            Write-Host ("  {0,-26} could not update {1}: {2}" -f $product.Name, $file, $_.Exception.Message) -ForegroundColor Red
        }
    }
}

Write-Host ''
if ($Uninstall) {
    foreach ($name in @($ScriptName) + $ExtraFiles) {
        $file = Join-Path $InstallDir $name
        if (Test-Path $file) { Remove-Item $file -Force }
    }
    foreach ($dName in @('lib', '__pycache__') + $ExtraDirs) {
        $dir = Join-Path $InstallDir $dName
        if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
    }
    if ((Test-Path $InstallDir) -and -not (Get-ChildItem $InstallDir -Force)) { Remove-Item $InstallDir -Force }
    Write-Host "Removed Vdot_MUTCD_sign_library from: $InstallDir"
} else {
    Write-Host 'How to run in MicroStation 2026:' -ForegroundColor Cyan
    if ($registered -gt 0) {
        Write-Host '  Python edition:  Utilities > Python (Python Manager) -> Vdot_MUTCD_sign_library -> Run'
    }
    Write-Host "  Python key-in:   PYTHON LOAD `"$TargetEntry`""
    $macro = Join-Path $InstallDir $VbaFileName
    if (Test-Path $macro) {
        Write-Host "  VBA edition:     VBA LOAD `"$($macro.Replace('\', '/'))`""
        Write-Host '                   VBA RUN [Vdot_MUTCD_sign_library]modMain.Main'
    }
    Write-Host "  2D Cell Library: $Cel2dEntry"
    Write-Host "  3D Cell Library: $Cel3dEntry"
}
Write-Host ''
if ($problems -gt 0) {
    Write-Host "Finished with $problems item(s) needing attention (see above)." -ForegroundColor Yellow
    exit 2
}
Write-Host 'Finished.' -ForegroundColor Green
exit 0
