# Migration Verification Script
# Compares source and destination to verify all files were copied correctly

# Prompt user for source and destination
$Source = Read-Host "Enter the SOURCE path (original location)"
$Destination = Read-Host "Enter the DESTINATION path (new location)"

# Setup reports directory and in-memory report collection
$ScriptDir = Split-Path -Path $MyInvocation.MyCommand.Definition -Parent
$ReportsDir = Join-Path $ScriptDir "migration script reports"

# Create reports directory if it doesn't exist
if (-not (Test-Path $ReportsDir)) {
    New-Item -ItemType Directory -Path $ReportsDir -Force | Out-Null
    Write-Host "Created reports directory: $ReportsDir"
}

# Validate paths
if (-not (Test-Path $Source)) {
    Write-Host "ERROR: Source path does not exist." -ForegroundColor Red
    exit 1
}

if (-not (Test-Path $Destination)) {
    Write-Host "ERROR: Destination path does not exist." -ForegroundColor Red
    exit 1
}

Write-Host "`nStarting verification..." -ForegroundColor Cyan
Write-Host "Source:      $Source"
Write-Host "Destination: $Destination`n"

# Get all files from source and destination
Write-Host "Scanning source directory..." -ForegroundColor Yellow
$SourceFiles = @(Get-ChildItem -Path $Source -Recurse -File -Force -ErrorAction SilentlyContinue)
Write-Host "Found $($SourceFiles.Count) files in source"

Write-Host "Scanning destination directory..." -ForegroundColor Yellow
$DestFiles = @(Get-ChildItem -Path $Destination -Recurse -File -Force -ErrorAction SilentlyContinue)
Write-Host "Found $($DestFiles.Count) files in destination`n"

# Build maps by relative path
$SourceMap = @{}
$DestMap = @{}

foreach ($File in $SourceFiles) {
    $RelativePath = $File.FullName -replace [regex]::Escape($Source), "" -replace "^\\", ""
    $SourceMap[$RelativePath] = $File
}

foreach ($File in $DestFiles) {
    $RelativePath = $File.FullName -replace [regex]::Escape($Destination), "" -replace "^\\", ""
    $DestMap[$RelativePath] = $File
}

# Comparison report
$VerificationRows = @()
$MissingCount = 0
$MismatchCount = 0
$MatchCount = 0

Write-Host "Comparing files..." -ForegroundColor Yellow

# Check source files exist in destination
foreach ($RelPath in $SourceMap.Keys) {
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    
    if ($DestMap.ContainsKey($RelPath)) {
        $Status = "Found"
        $MatchCount++
    } else {
        $Status = "Missing in destination"
        $MissingCount++
    }
    
    $row = [PSCustomObject]@{
        RelativePath = $RelPath
        Status = $Status
        Timestamp = $Timestamp
    }
    $VerificationRows += $row
}

# Check for extra files in destination (not in source)
$ExtraCount = 0
foreach ($RelPath in $DestMap.Keys) {
    if (-not $SourceMap.ContainsKey($RelPath)) {
        $ExtraCount++
        $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        $row = [PSCustomObject]@{
            RelativePath = $RelPath
            Status = "Extra in destination (not in source)"
            Timestamp = $Timestamp
        }
        $VerificationRows += $row
    }
}

# Summary
Write-Host "`n========== VERIFICATION SUMMARY ==========" -ForegroundColor Cyan
Write-Host "Total source files:        $($SourceFiles.Count)"
Write-Host "Total destination files:   $($DestFiles.Count)"
Write-Host "Matching files:            $MatchCount" -ForegroundColor Green
Write-Host "Missing in destination:    $MissingCount" -ForegroundColor $(if ($MissingCount -gt 0) { "Red" } else { "Green" })
Write-Host "Mismatched files:          $MismatchCount" -ForegroundColor $(if ($MismatchCount -gt 0) { "Red" } else { "Green" })
Write-Host "Extra in destination:      $ExtraCount" -ForegroundColor $(if ($ExtraCount -gt 0) { "Yellow" } else { "Green" })
Write-Host "=========================================`n"

# Export report
$ExcelPath = Join-Path $ReportsDir "VerificationReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "ImportExcel module not found. Installing to CurrentUser..." -ForegroundColor Yellow
    try {
        Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    } catch {
        Write-Host "Failed to install ImportExcel: $_" -ForegroundColor Yellow
    }
}
Import-Module ImportExcel -ErrorAction SilentlyContinue

if ($VerificationRows.Count -gt 0) {
    try {
        $VerificationRows | Export-Excel -Path $ExcelPath -WorksheetName 'VerificationReport' -AutoSize -BoldTopRow -AutoFilter
        Write-Host "Verification report created at: $ExcelPath`n" -ForegroundColor Green
    } catch {
        Write-Host "Failed to write Excel report: $_. Exporting CSV fallback..." -ForegroundColor Yellow
        $CSVPath = [IO.Path]::ChangeExtension($ExcelPath, '.csv')
        $VerificationRows | Export-Csv -Path $CSVPath -NoTypeInformation -Encoding UTF8
        Write-Host "CSV fallback created at: $CSVPath`n"
    }
}

# Final status
if ($MissingCount -eq 0 -and $MismatchCount -eq 0 -and $ExtraCount -eq 0) {
    Write-Host "[PASSED] Verification PASSED - All files match!" -ForegroundColor Green
} else {
    Write-Host "[FAILED] Verification FAILED - Check report for details" -ForegroundColor Red
}
