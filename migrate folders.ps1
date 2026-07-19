# Optional script parameters for non-interactive use
param(
    [string]$SourceParam,
    [string]$DestinationParam,
    [switch]$NoProgress
)

# Prompt user for source and destination (use params if provided)
if ($PSBoundParameters.ContainsKey('SourceParam') -and $SourceParam) {
    $Source = $SourceParam
} else {
    $Source = Read-Host "Enter the SOURCE path"
}

if ($PSBoundParameters.ContainsKey('DestinationParam') -and $DestinationParam) {
    $Destination = $DestinationParam
} else {
    $Destination = Read-Host "Enter the DESTINATION path"
}

# Setup reports directory and in-memory report collection
$ScriptDir = Split-Path -Path $MyInvocation.MyCommand.Definition -Parent
$ReportsDir = Join-Path $ScriptDir "migration script reports"

# Create reports directory if it doesn't exist
if (-not (Test-Path $ReportsDir)) {
    New-Item -ItemType Directory -Path $ReportsDir -Force | Out-Null
    Write-Host "Created reports directory: $ReportsDir"
}

# Prepare in-memory report rows and counter (will export to .xlsx at end)
$ReportRows = @()
$FileID = 0
# Excel file path (timestamped)
$ExcelPath = Join-Path $ReportsDir "MigrationLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
$RoboLogPath = Join-Path $ReportsDir "MigrationLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"

# Validate source path
if (-not (Test-Path $Source)) {
    Write-Host "ERROR: Source path does not exist." -ForegroundColor Red
    exit 1
}

# Create destination if it doesn't exist
if (-not (Test-Path $Destination)) {
    Write-Host "Destination does not exist. Creating it..."
    New-Item -ItemType Directory -Path $Destination | Out-Null
}

Write-Host "`nStarting copy operation..." -ForegroundColor Cyan
Write-Host "Source:      $Source"
Write-Host "Destination: $Destination"
Write-Host "Log File:    $ExcelPath"
Write-Host "Robocopy Log: $RoboLogPath`n"

# Estimate total items for progress (fast sampling to avoid full directory walk)
$UseEstimate = $true
$TotalItems = 0
$LastPercent = -1
$UpdateInterval = 50
if ($UseEstimate) {
    try {
        $SampleLimit = 500
        $Sample = Get-ChildItem -Path $Source -Recurse -Force -File -ErrorAction SilentlyContinue | Select-Object -First $SampleLimit
        $SampleCount = ($Sample | Measure-Object).Count
        if ($SampleCount -lt $SampleLimit) {
            $TotalItems = $SampleCount
        } else {
            # If we hit the sample limit assume a larger tree; use a conservative multiplier
            $TotalItems = [int]($SampleCount * 10)
        }
    } catch {
        $TotalItems = 1000
    }
} else {
    try {
        $TotalItems = (Get-ChildItem -Path $Source -Recurse -Force -File -ErrorAction Stop | Measure-Object).Count
    } catch {
        $TotalItems = 1000
    }
}
if (-not $TotalItems -or $TotalItems -lt 1) { $TotalItems = 1 }

# Initial progress
if (-not $NoProgress) { Write-Progress -Activity "Migrating files" -Status "Starting..." -PercentComplete 0 -Id 1 }

# Robocopy options:
# /E        = Copy all subdirectories, including empty ones
# /COPY:DAT = Copy Data, Attributes, Timestamps
# /DCOPY:T  = Copy directory timestamps
# /R:3      = Retry 3 times on failure
# /W:5      = Wait 5 seconds between retries
# /V        = Verbose output
# /ETA      = Show estimated time remaining
# /TEE      = Output to console and log (console only here)
# /NP       = No progress percentage spam (optional – remove if you want it)

$RoboArgs = @(
    "`"$Source`"",
    "`"$Destination`"",
    "/E",
    "/COPY:DAT",
    "/DCOPY:T",
    "/R:3",
    "/W:5",
    "/V",
    "/ETA",
    "/TEE",
    "/LOG:`"$RoboLogPath`""
)

"# Track any skipped items during robocopy"
$SkippedItems = @()

# Ensure robocopy log exists and start robocopy as a separate process so we can give live progress
New-Item -Path $RoboLogPath -ItemType File -Force | Out-Null

# Start robocopy process (will write to the log)
$proc = Start-Process -FilePath robocopy -ArgumentList $RoboArgs -NoNewWindow -PassThru

# Poll destination file count while robocopy runs to provide live progress
while (-not $proc.HasExited) {
    if (-not $NoProgress) {
        try {
            $currentCount = (Get-ChildItem -Path $Destination -Recurse -File -ErrorAction SilentlyContinue | Measure-Object).Count
        } catch {
            $currentCount = 0
        }
        $percent = [int](($currentCount / $TotalItems) * 100)
        if ($percent -gt 100) { $percent = 100 }
        if ($percent -ne $LastPercent) {
            if ($UseEstimate) {
                Write-Progress -Id 1 -Activity "Migrating files" -Status "$currentCount / ~$TotalItems files" -PercentComplete $percent
            } else {
                Write-Progress -Id 1 -Activity "Migrating files" -Status "$currentCount / $TotalItems files" -PercentComplete $percent
            }
            $LastPercent = $percent
        }
    }
    Start-Sleep -Seconds 1
}

# Wait for robocopy to finish and capture exit code
$proc.WaitForExit()
$ExitCode = $proc.ExitCode

# Read the robocopy log for parsing (after completion)
$RoboOutput = @()
if (Test-Path $RoboLogPath) { $RoboOutput = Get-Content -Path $RoboLogPath -ErrorAction SilentlyContinue }

# Parse robocopy output for files and directories (post-run)
$CurrentDirectory = $Source
foreach ($Line in $RoboOutput) {
    Write-Host $Line
    if ($Line -match '^\s+\d+\s+(.+?)\\?$') { $CurrentDirectory = $Matches[1] }
    if ($Line -match 'New File|New Dir') {
        $FileID++
        $CleanedLine = $Line -replace '^\s*(New File|New Dir)\s+(\d+\s+)?', ''
        $CleanedLine = $CleanedLine -replace '\s+\d{2}:\d{2}\s*->\s*\d{2}:\d{2}.*$', ''
        $CleanedLine = $CleanedLine.Trim()
        if ($CleanedLine) {
            $Type = if ($Line -match 'New Dir') { "Directory" } else { "File" }
            if ($Type -eq "Directory") {
                $FullSourcePath = Join-Path $Source $RelativePath
                $RelativePath = $CleanedLine -replace [regex]::Escape($Source), "" -replace "^\\", ""
            } else {
                $FullSourcePath = Join-Path $Source $CleanedLine
                $RelativePath = $CleanedLine
            }
            $DestinationFullPath = Join-Path $Destination $RelativePath
            $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            $row = [PSCustomObject]@{
                FileID = $FileID
                SourcePath = $FullSourcePath
                DestinationPath = $DestinationFullPath
                FileName = $CleanedLine
                Type = $Type
                Status = 'Success'
                Timestamp = $Timestamp
            }
            $ReportRows += $row
            # Update progress (throttled)
            $percent = [int](($FileID / $TotalItems) * 100)
            if ($percent -gt 100) { $percent = 100 }
            $shouldUpdate = $false
            if ($percent -ne $LastPercent) { $shouldUpdate = $true }
            if (($FileID % $UpdateInterval) -eq 0) { $shouldUpdate = $true }
            if ($FileID -eq $TotalItems) { $shouldUpdate = $true }
            if ($shouldUpdate) {
                if (-not $NoProgress) {
                    if ($UseEstimate) {
                        Write-Progress -Id 1 -Activity "Migrating files" -Status "$FileID / ~$TotalItems : $CleanedLine" -PercentComplete $percent
                    } else {
                        Write-Progress -Id 1 -Activity "Migrating files" -Status "$FileID / $TotalItems : $CleanedLine" -PercentComplete $percent
                    }
                }
                $LastPercent = $percent
            }
        }
    }
}

if (-not $NoProgress) { Write-Progress -Id 1 -Activity "Migrating files" -Completed }

Write-Host "`nRobocopy finished with exit code: $ExitCode"
# Report totals
Write-Host "Total files processed: $FileID"

# Parse robocopy log for skipped/failed items
if (Test-Path $RoboLogPath) {
    $LogContent = Get-Content $RoboLogPath
    foreach ($LogLine in $LogContent) {
        # Look for lines indicating skipped files (ERROR or *SKIP*)
        if ($LogLine -match '(ERROR|SKIP|Access Denied|Filename too long)') {
            # Extract path if available
            if ($LogLine -match '^\s*(.+?)\s*(ERROR|SKIP|Access Denied|Filename too long)') {
                $SkippedPath = $Matches[1].Trim()
                if ($SkippedPath -and $SkippedPath -ne "") {
                    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                    $FileID++
                    $row = [PSCustomObject]@{
                        FileID = $FileID
                        SourcePath = $SkippedPath
                        DestinationPath = "N/A"
                        FileName = Split-Path -Leaf $SkippedPath
                        Type = "File/Dir"
                        Status = "Skipped"
                        Timestamp = $Timestamp
                    }
                    $ReportRows += $row
                }
            }
        }
    }
}

# Ensure ImportExcel is available and export the report
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "ImportExcel module not found. Installing to CurrentUser (may prompt)..." -ForegroundColor Yellow
    try {
        Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    } catch {
        Write-Host "Failed to install ImportExcel: $_" -ForegroundColor Yellow
    }
}
Import-Module ImportExcel -ErrorAction SilentlyContinue

if ($ReportRows.Count -gt 0) {
    try {
        $ReportRows | Export-Excel -Path $ExcelPath -WorksheetName 'MigrationLog' -AutoSize -BoldTopRow -AutoFilter
        Write-Host "Excel report created at: $ExcelPath`n"
    } catch {
        Write-Host "Failed to write Excel report: $_. Exporting CSV fallback..." -ForegroundColor Yellow
        $CSVPath = [IO.Path]::ChangeExtension($ExcelPath, '.csv')
        $ReportRows | Export-Csv -Path $CSVPath -NoTypeInformation -Encoding UTF8
        Write-Host "CSV fallback created at: $CSVPath`n"
    }
} else {
    Write-Host "No report rows to export.`n"
}

# Robocopy exit codes: 0–7 are success states
if ($ExitCode -le 7) {
    Write-Host "Copy completed successfully." -ForegroundColor Green
} else {
    Write-Host "Copy completed with errors. Check output above." -ForegroundColor Yellow
}
