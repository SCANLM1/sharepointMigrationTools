#Requires -Version 5.1
<#
.SYNOPSIS
    Robocopy helper for SP migration staging: create parent at destination, copy only the selected folder into it.

.DESCRIPTION
    - Prompts for SOURCE (folder) and DESTINATION ROOT.
    - Creates the SOURCE's PARENT folder (by name) at DESTINATION ROOT.
    - Copies ONLY the selected SOURCE folder into that parent.
    - Preserves ACLs/timestamps and logs output.

.NOTES
    Exit codes: Robocopy 0–7 = success, >=8 = failure.
#>

[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Add-ExtendedPrefix {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    if ($Path.StartsWith("\\?\")) { return $Path }
    if ($Path.StartsWith("\\")) { return "\\?\UNC\" + $Path.TrimStart('\') }
    return "\\?\" + $Path
}

Write-Host ""
Write-Host "=== Robocopy SP Migration Helper (Create parent, copy selected folder) ===" -ForegroundColor Cyan
Write-Host ""

# --- Prompt for inputs ---
$Source = Read-Host 'Enter FULL path of the SOURCE folder (e.g. C:\Data\Dept\ProjectA)'
$Source = $Source.Trim('"').Trim()
if (-not (Test-Path -LiteralPath $Source -PathType Container)) {
    Write-Error "Source path does not exist or is not a folder: `"$Source`""
    exit 1
}

$DestRoot = Read-Host 'Enter FULL path of the DESTINATION root (e.g. D:\MigrationTarget)'
$DestRoot = $DestRoot.Trim('"').Trim()
if (-not (Test-Path -LiteralPath $DestRoot -PathType Container)) {
    Write-Host "[INFO] Destination root does not exist. Creating: $DestRoot" -ForegroundColor Yellow
    New-Item -ItemType Directory -Path $DestRoot -Force | Out-Null
}

# --- Derive names and target paths ---
$SourceDir        = Get-Item -LiteralPath $Source
$SourceFolderName = $SourceDir.Name
$SourceParentPath = Split-Path -LiteralPath $SourceDir.FullName -Parent
if (-not $SourceParentPath) {
    Write-Error "Could not determine parent path from: `"$Source`""
    exit 1
}
$ParentFolderName = Split-Path -Path $SourceParentPath -Leaf
if (-not $ParentFolderName) {
    Write-Error "Could not determine parent folder name from: `"$SourceParentPath`""
    exit 1
}

$TargetParent   = Join-Path -Path $DestRoot -ChildPath $ParentFolderName
$TargetSelected = Join-Path -Path $TargetParent -ChildPath $SourceFolderName

# Ensure destination parent exists (this is the “copy parent” requirement)
New-Item -ItemType Directory -Path $TargetParent -Force | Out-Null
# And ensure the selected folder container exists (optional; robocopy can create it, but we make it explicit)
New-Item -ItemType Directory -Path $TargetSelected -Force | Out-Null

# --- Logging ---
$ts     = Get-Date -Format 'yyyy-MM-dd_HHmmss'
$LogDir = Join-Path $DestRoot '_robologs'
New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
$LogFile = Join-Path $LogDir ("robo_{0}_{1}_{2}.log" -f $ParentFolderName, $SourceFolderName, $ts)

# --- Summary ---
Write-Host ""
Write-Host ("Source folder        : {0}" -f $Source) -ForegroundColor Gray
Write-Host ("Parent folder (name) : {0}" -f $ParentFolderName) -ForegroundColor Gray
Write-Host ("Destination root     : {0}" -f $DestRoot) -ForegroundColor Gray
Write-Host ("Will create/copy to  : {0}" -f $TargetSelected) -ForegroundColor Yellow
Write-Host ("Log file             : {0}" -f $LogFile) -ForegroundColor Gray
Write-Host ""

# --- Robocopy switches ---
# /COPY:DATSO  Preserve Data, Attributes, Timestamps, Security (ACLs), Owner
# /DCOPY:DAT   Preserve directory data/attributes/timestamps
# /R:3 /W:5    Retries
# /MT:32       Multi-threaded copy
# /XJ          Exclude junctions
# /XO          Skip older files (keep newer at destination)
# /FFT /DST    Timestamp tolerance + DST adjust
# /Z           Restartable
# /NP /NFL /NDL Cleaner logs, /ETA for estimates, /TEE to mirror to console
$commonSwitches = @(
    '/E',
    '/COPY:DATSO','/DCOPY:DAT',
    '/R:3','/W:5',
    '/MT:32',
    '/XJ','/XO','/FFT','/DST','/Z',
    '/NP','/NFL','/NDL','/ETA',
    "/LOG+:$LogFile", '/TEE'
)

# If you want to exclude common junk files, uncomment:
# $commonSwitches += @('/XF','Thumbs.db','~$*','*.tmp')

# --- Invoke robocopy: copy only the selected folder into the created parent ---
$robSource = Add-ExtendedPrefix -Path $SourceDir.FullName
$robDest   = Add-ExtendedPrefix -Path $TargetSelected
$what      = '*'

Write-Host "[INFO] Copying selected folder into its parent at destination: $ParentFolderName\$SourceFolderName" -ForegroundColor Cyan
Write-Host "[START] $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Green

& robocopy $robSource $robDest $what @commonSwitches
$rc = $LASTEXITCODE

Write-Host ""
Write-Host "[END] $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Green
Write-Host ("Robocopy exit code: {0}" -f $rc) -ForegroundColor Gray

if ($rc -ge 8) {
    Write-Host "[ERROR] Robocopy reported a failure. See log: $LogFile" -ForegroundColor Red
    exit $rc
} else {
    Write-Host ("[OK] Completed with success code {0}. See log: {1}" -f $rc, $LogFile) -ForegroundColor Green
    exit 0
}
