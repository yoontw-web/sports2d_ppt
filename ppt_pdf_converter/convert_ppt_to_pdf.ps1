param(
    [string]$InputDir = (Join-Path $PSScriptRoot "ppts_to_convert"),
    [string]$OutputDir = (Join-Path $PSScriptRoot "converted_pdf"),
    [switch]$Recurse
)

$ErrorActionPreference = "Stop"

Write-Host "=========================================="
Write-Host "PPT -> PDF Converter"
Write-Host "=========================================="
Write-Host "Input : $InputDir"
Write-Host "Output: $OutputDir"
Write-Host ""

if (-not (Test-Path $InputDir)) {
    New-Item -ItemType Directory -Path $InputDir | Out-Null
    Write-Host "[INFO] Input folder was missing and has been created."
    Write-Host "       Put .ppt/.pptx files in this folder and run again."
    exit 0
}

if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir | Out-Null
}

$inputRoot = [System.IO.Path]::GetFullPath((Resolve-Path $InputDir).Path).TrimEnd('\')
$outputRoot = [System.IO.Path]::GetFullPath((Resolve-Path $OutputDir).Path).TrimEnd('\')

if ($outputRoot.Equals($inputRoot, [System.StringComparison]::OrdinalIgnoreCase) -or
    $outputRoot.StartsWith($inputRoot + "\", [System.StringComparison]::OrdinalIgnoreCase)) {
    Write-Host "[ERROR] Output folder must be outside input folder."
    Write-Host ("        Input : {0}" -f $inputRoot)
    Write-Host ("        Output: {0}" -f $outputRoot)
    exit 1
}

$searchOption = if ($Recurse) { "-Recurse" } else { "" }
$pptFiles = if ($Recurse) {
    Get-ChildItem -Path $InputDir -Recurse -File | Where-Object {
        $_.Extension -in @(".ppt", ".pptx") -and -not $_.Name.StartsWith("~$")
    }
} else {
    Get-ChildItem -Path $InputDir -File | Where-Object {
        $_.Extension -in @(".ppt", ".pptx") -and -not $_.Name.StartsWith("~$")
    }
}

if (-not $pptFiles -or $pptFiles.Count -eq 0) {
    Write-Host "[INFO] No .ppt/.pptx files found."
    Write-Host "       Put files into: $InputDir"
    exit 0
}

$app = $null
$okCount = 0
$failCount = 0

try {
    $app = New-Object -ComObject PowerPoint.Application
    # Some PowerPoint environments block hidden automation.
    # Keep app visible to avoid "Hiding the application window is not allowed."
    try { $app.Visible = -1 } catch {}
    try { $app.DisplayAlerts = 1 } catch {}

    $total = $pptFiles.Count
    $idx = 0

    foreach ($file in $pptFiles) {
        $idx++
        Write-Host ("[{0}/{1}] {2}" -f $idx, $total, $file.Name)

        $presentation = $null
        try {
            $relativeDir = ""
            if ($Recurse) {
                $parentPath = $file.Directory.FullName
                if ($parentPath.Length -gt $inputRoot.Length -and
                    $parentPath.StartsWith($inputRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $relativeDir = $parentPath.Substring($inputRoot.Length).TrimStart('\')
                }
            }

            $targetDir = if ([string]::IsNullOrWhiteSpace($relativeDir) -or $relativeDir -eq ".") {
                $outputRoot
            } else {
                Join-Path $outputRoot $relativeDir
            }
            $targetDir = [System.IO.Path]::GetFullPath($targetDir)

            if ($targetDir.Equals($inputRoot, [System.StringComparison]::OrdinalIgnoreCase) -or
                $targetDir.StartsWith($inputRoot + "\", [System.StringComparison]::OrdinalIgnoreCase)) {
                throw ("Safety check failed: target directory resolved into input folder: {0}" -f $targetDir)
            }
            if (-not (Test-Path $targetDir)) {
                New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
            }

            $pdfPath = Join-Path $targetDir ($file.BaseName + ".pdf")
            # Open with window visible for compatibility with restricted environments.
            $presentation = $app.Presentations.Open($file.FullName, $true, $false, $true)
            $presentation.SaveAs($pdfPath, 32)
            $presentation.Close()
            $presentation = $null

            Write-Host ("  [OK] {0}" -f $pdfPath)
            $okCount++
        } catch {
            if ($presentation -ne $null) {
                try { $presentation.Close() } catch {}
            }
            Write-Host ("  [FAIL] {0}" -f $_.Exception.Message)
            $failCount++
        }
    }
} catch {
    Write-Host "[ERROR] Failed to start PowerPoint COM automation."
    Write-Host ("        " + $_.Exception.Message)
    exit 1
} finally {
    if ($app -ne $null) {
        try { $app.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host ""
Write-Host "=========================================="
Write-Host ("Done - Success: {0}, Failed: {1}" -f $okCount, $failCount)
Write-Host ("PDF folder: {0}" -f $OutputDir)
Write-Host "=========================================="

if ($failCount -gt 0) {
    exit 2
}

exit 0
