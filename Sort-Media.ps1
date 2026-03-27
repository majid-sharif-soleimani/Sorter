[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$Source,

    [Parameter(Mandatory)]
    [string]$Destination
)

# ── Supported file types ──────────────────────────────────────────────────────
$imageExtensions = @(
    '.jpg', '.jpeg', '.png', '.gif', '.bmp',
    '.tiff', '.tif', '.heic', '.heif',
    '.raw', '.cr2', '.cr3', '.nef', '.arw', '.dng'
)
$videoExtensions = @(
    '.mp4', '.mov', '.avi', '.mkv', '.wmv',
    '.flv', '.m4v', '.3gp', '.mts', '.m2ts',
    '.mpg', '.mpeg'
)
$supported = $imageExtensions + $videoExtensions

# ── Validate paths ────────────────────────────────────────────────────────────
if (-not (Test-Path -LiteralPath $Source -PathType Container)) {
    Write-Error "Source folder not found: $Source"
    exit 1
}

if (-not (Test-Path -LiteralPath $Destination)) {
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    Write-Host "Created destination folder: $Destination"
}

# ── Shell COM object for reading EXIF / media metadata ────────────────────────
$shell = New-Object -ComObject Shell.Application

function Get-MediaDate {
    <#
    .SYNOPSIS
        Returns the best available capture/creation date for a media file.
    .DESCRIPTION
        Checks Shell property index 12 ("Date taken") for images and
        index 208 ("Media created") for videos.  Falls back to the
        earlier of the file's CreationTime / LastWriteTime.
    #>
    param([System.IO.FileInfo]$File)

    $shellFolder = $shell.Namespace($File.DirectoryName)
    $shellFile   = $shellFolder.ParseName($File.Name)

    foreach ($index in 12, 208) {
        $raw = $shellFolder.GetDetailsOf($shellFile, $index)
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            # Strip Unicode control / formatting characters (e.g. U+200E LRM)
            $clean  = [regex]::Replace($raw, '\p{C}', '').Trim()
            $parsed = [DateTime]::MinValue
            if ([DateTime]::TryParse($clean, [ref]$parsed)) {
                return $parsed
            }
        }
    }

    # Fallback: use whichever timestamp is earlier
    if ($File.CreationTime -lt $File.LastWriteTime) {
        return $File.CreationTime
    }
    return $File.LastWriteTime
}

# ── Collect files ─────────────────────────────────────────────────────────────
$files = Get-ChildItem -LiteralPath $Source -File -Recurse |
         Where-Object { $supported -contains $_.Extension.ToLower() }

if (-not $files) {
    Write-Host 'No supported media files found in source.'
    exit 0
}

$total = $files.Count
Write-Host "Found $total file(s) to process.`n"

# ── Move files ────────────────────────────────────────────────────────────────
$moved     = 0
$errors    = 0
$cancelled = $false
$i         = 0

try {
    foreach ($file in $files) {
        $i++
        $pct = [int](($i / $total) * 100)

        Write-Progress `
            -Activity         'Sorting media files' `
            -Status           "[$i / $total]  $($file.Name)" `
            -PercentComplete  $pct `
            -CurrentOperation "Moved: $moved  |  Errors: $errors"

        try {
            $date      = Get-MediaDate -File $file
            $yearMonth = '{0}\{1:D2}' -f $date.Year, $date.Month
            $targetDir = Join-Path $Destination $yearMonth

            if (-not (Test-Path -LiteralPath $targetDir)) {
                New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
            }

            $dest = Join-Path $targetDir $file.Name

            # Resolve name collisions by appending _1, _2, …
            if (Test-Path -LiteralPath $dest) {
                $base    = [IO.Path]::GetFileNameWithoutExtension($file.Name)
                $ext     = $file.Extension
                $counter = 1
                do {
                    $dest = Join-Path $targetDir ('{0}_{1}{2}' -f $base, $counter, $ext)
                    $counter++
                } while (Test-Path -LiteralPath $dest)
            }

            if ($PSCmdlet.ShouldProcess($file.FullName, "Move to $dest")) {
                Move-Item -LiteralPath $file.FullName -Destination $dest
                Write-Host ('  {0,-45}  ->  {1}' -f $file.Name, $yearMonth)
                $moved++
            }
        }
        catch {
            Write-Warning "Failed to move '$($file.Name)': $_"
            $errors++
        }
    }
}
catch [System.Management.Automation.PipelineStoppedException] {
    $cancelled = $true
    Write-Host "`nCancelled." -ForegroundColor Yellow
}
finally {
    Write-Progress -Activity 'Sorting media files' -Completed
    [Runtime.InteropServices.Marshal]::ReleaseComObject($shell) | Out-Null

    # ── Summary ───────────────────────────────────────────────────────────────
    $remaining = $total - $i
    if ($cancelled) {
        Write-Host ('Stopped at file {0} of {1}.  Moved: {2}  |  Errors: {3}  |  Skipped: {4}' `
            -f $i, $total, $moved, $errors, $remaining)
    } else {
        Write-Host ("`nDone.  Moved: {0}  |  Errors: {1}" -f $moved, $errors)
    }
}
