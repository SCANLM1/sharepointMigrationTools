# ============================================================
#  SharePoint Path Length Checker  (Optimised)
#
#  Hardcoded for: wadegroupnz.sharepoint.com
#  Site         : Sales and Customer Care
#  Library      : Shared Documents
#
#  The SharePoint prefix length is subtracted from the 400-char
#  total URL limit to give the real remaining budget for file paths.
#
#  Usage:
#    .\Check-SharePointPaths.ps1
#    .\Check-SharePointPaths.ps1 -RootPath "C:\MyFolder"
#    .\Check-SharePointPaths.ps1 -RootPath "C:\MyFolder" -ExportCsv
# ============================================================

param (
    [string]$RootPath = "",
    [switch]$ExportCsv
)

# ── Configuration ──────────────────────────────────────────
$SharePointPrefix = "https://wadegroupnz.sharepoint.com/sites/SalesandCustomerCare/Shared Documents/"
$TotalUrlLimit    = 400
$PathLimit        = $TotalUrlLimit - $SharePointPrefix.Length  # 326 chars remaining for file path
$NameLimit        = 128
$IllegalRegex     = '[~"#%&*:<>?/\\{|}]'
# ───────────────────────────────────────────────────────────

if (-not $RootPath) {
    $RootPath = (Read-Host "`nEnter the directory path to scan").Trim('"').Trim()
}

$RootPath = [System.IO.Path]::GetFullPath($RootPath)

if (-not (Test-Path -LiteralPath $RootPath -PathType Container)) {
    Write-Host "`n  ERROR: Not a valid directory: $RootPath" -ForegroundColor Red
    exit 1
}

# Ensure root has trailing separator for clean substring trimming
$RootPrefix = $RootPath.TrimEnd('\') + '\'

Write-Host "`n  Scanning: $RootPath ..." -ForegroundColor Cyan
$sw = [System.Diagnostics.Stopwatch]::StartNew()

# ── Scan — single pipeline, minimal overhead ───────────────
$results = Get-ChildItem -LiteralPath $RootPath -Recurse -Force -ErrorAction SilentlyContinue |
    ForEach-Object {
        $relPath = $_.FullName.Substring($RootPrefix.Length)
        $name    = $_.Name

        $issues = [System.Collections.Generic.List[string]]::new()

        if ($relPath.Length -gt $PathLimit) { $issues.Add("Path too long ($($relPath.Length) > $PathLimit)") }
        if ($name.Length   -gt $NameLimit)  { $issues.Add("Name too long ($($name.Length) > $NameLimit)") }
        if ($name -match $IllegalRegex)      { $issues.Add("Illegal chars: $(([regex]::Matches($name, $IllegalRegex).Value | Select-Object -Unique) -join ' ')") }
        if ($name -match '^\s|\s$|\.$')      { $issues.Add("Starts/ends with space or ends with period") }

        if ($issues.Count -gt 0) {
            [PSCustomObject]@{
                Type         = if ($_.PSIsContainer) { "Folder" } else { "File" }
                RelativePath = $relPath
                PathLength   = $relPath.Length
                Name         = $name
                NameLength   = $name.Length
                Issues       = $issues -join "; "
            }
        }
    }

$sw.Stop()

# ── Summary ────────────────────────────────────────────────
Write-Host ""
Write-Host ("=" * 70) -ForegroundColor DarkGray
Write-Host "  SharePoint Path Checker Results" -ForegroundColor White
Write-Host ("=" * 70) -ForegroundColor DarkGray
Write-Host "  Root scanned : $RootPath"
Write-Host "  Scanned in   : $($sw.Elapsed.TotalSeconds.ToString('0.00'))s"
Write-Host "  SP Prefix    : $SharePointPrefix ($($SharePointPrefix.Length) chars)"
Write-Host "  URL budget   : $TotalUrlLimit total - $($SharePointPrefix.Length) prefix = $PathLimit chars for file paths"
Write-Host "  Name limit   : $NameLimit chars"
Write-Host ("=" * 70) -ForegroundColor DarkGray
Write-Host ""

if (-not $results) {
    Write-Host "  No issues found! All paths are within SharePoint limits." -ForegroundColor Green
    Write-Host ""
    exit 0
}

$count = @($results).Count
Write-Host "  $count item(s) with issues:" -ForegroundColor Yellow
Write-Host ""

# Path too long
$pathIssues = @($results | Where-Object { $_.Issues -like "*Path too long*" } | Sort-Object PathLength -Descending)
if ($pathIssues.Count) {
    Write-Host "  PATH TOO LONG ($($pathIssues.Count))" -ForegroundColor Red
    Write-Host "  $('Len'.PadLeft(5))  Path"
    Write-Host "  $('-'*5)  $('-'*60)"
    foreach ($r in $pathIssues) {
        Write-Host "  $("$($r.PathLength)".PadLeft(5))  $($r.RelativePath)"
    }
    Write-Host ""
}

# Name / char issues
$nameIssues = @($results | Where-Object { $_.Issues -like "*Name too long*" -or $_.Issues -like "*Illegal*" -or $_.Issues -like "*Starts/ends*" })
if ($nameIssues.Count) {
    Write-Host "  NAME / CHARACTER ISSUES ($($nameIssues.Count))" -ForegroundColor Magenta
    Write-Host "  $('Len'.PadLeft(5))  $('Name'.PadRight(50))  Issue"
    Write-Host "  $('-'*5)  $('-'*50)  $('-'*30)"
    foreach ($r in $nameIssues) {
        Write-Host "  $("$($r.NameLength)".PadLeft(5))  $($r.Name.PadRight(50))  $($r.Issues)"
    }
    Write-Host ""
}

# ── CSV Export ─────────────────────────────────────────────
if (-not $ExportCsv) {
    $ExportCsv = (Read-Host "  Save results to CSV? (y/n)").ToLower() -eq 'y'
}

if ($ExportCsv) {
    $outputDir = Join-Path $PSScriptRoot "SharePointPathResults"
    if (-not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir | Out-Null }
    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $csvPath = Join-Path $outputDir "sharepoint_path_issues_$timestamp.csv"
    $results | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
    Write-Host ""
    Write-Host "  CSV saved to: $csvPath" -ForegroundColor Green
    Write-Host ""
}