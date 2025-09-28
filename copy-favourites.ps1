# PowerShell script to copy favorite photos to a subfolder
param(
    [Parameter(Mandatory=$false)]
    [string]$SourcePath = (Get-Location).Path,
    
    [Parameter(Mandatory=$false)]
    [string]$FavoritesFolder = "favourites"
)

# Common image file extensions
$imageExtensions = @('*.jpg', '*.jpeg', '*.png', '*.gif', '*.bmp', '*.tiff', '*.tif', '*.webp', '*.heic', '*.raw', '*.cr2', '*.nef', '*.arw')

Write-Host "Scanning for favorite photos in: $SourcePath" -ForegroundColor Green

# Create the favourites subfolder if it doesn't exist
$favoritesPath = Join-Path -Path $SourcePath -ChildPath $FavoritesFolder
if (-not (Test-Path -Path $favoritesPath)) {
    New-Item -ItemType Directory -Path $favoritesPath -Force | Out-Null
    Write-Host "Created folder: $favoritesPath" -ForegroundColor Yellow
}

# Initialize counters
$totalProcessed = 0
$favoritesCopied = 0
$errors = 0

# Get all image files in the source directory (excluding the favourites folder)
$imageFiles = Get-ChildItem -Path $SourcePath -File | Where-Object {
    $extension = "*" + $_.Extension.ToLower()
    $imageExtensions -contains $extension -and $_.DirectoryName -ne $favoritesPath
}

Write-Host "Found $($imageFiles.Count) image files to check" -ForegroundColor Cyan

foreach ($file in $imageFiles) {
    $totalProcessed++
    
    try {
        # Load the Shell.Application COM object to check file properties
        $shell = New-Object -ComObject Shell.Application
        $folder = $shell.Namespace($file.DirectoryName)
        $item = $folder.ParseName($file.Name)
        
        # Check if the file is marked as favorite
        # Property 19 is the "Rating" property in Windows
        $rating = $folder.GetDetailsOf($item, 19)
        
        # Also check for tags that might indicate favorites
        $tags = $folder.GetDetailsOf($item, 18) # Tags property
        
        # Check if rated (usually 4-5 stars) or tagged as favorite
        $isFavorite = $false
        
        # Check if rated (usually 4-5 stars) or tagged as favorite
        $isFavorite = $false
        
        if ($rating -match "^[4-5] Stars?$" -or $rating -match "★★★★" -or $rating -match "★★★★★") {
            $isFavorite = $true
        }
        
        if ($tags -and ($tags -match "favorite" -or $tags -match "favourite")) {
            $isFavorite = $true
        }
        
        # Alternative method: Check if file has been marked with Windows "Love" rating
        # This uses extended file attributes
        $fileInfo = Get-ItemProperty -Path $file.FullName -ErrorAction SilentlyContinue
        
        if ($isFavorite) {
            $destinationPath = Join-Path -Path $favoritesPath -ChildPath $file.Name
            
            # Check if file already exists in destination
            if (Test-Path -Path $destinationPath) {
                Write-Host "Skipping (already exists): $($file.Name)" -ForegroundColor Yellow
            } else {
                Copy-Item -Path $file.FullName -Destination $destinationPath -Force
                Write-Host "Copied favorite: $($file.Name)" -ForegroundColor Green
                $favoritesCopied++
            }
        }
        
        # Show progress every 50 files
        if ($totalProcessed % 50 -eq 0) {
            Write-Host "Processed $totalProcessed of $($imageFiles.Count) files..." -ForegroundColor Cyan
        }
        
    } catch {
        Write-Host "Error processing $($file.Name): $($_.Exception.Message)" -ForegroundColor Red
        $errors++
    }
}

# Summary
Write-Host "`n=== SUMMARY ===" -ForegroundColor Magenta
Write-Host "Total files processed: $totalProcessed" -ForegroundColor White
Write-Host "Favorites copied: $favoritesCopied" -ForegroundColor Green
Write-Host "Errors encountered: $errors" -ForegroundColor Red
Write-Host "Destination folder: $favoritesPath" -ForegroundColor White

if ($favoritesCopied -eq 0) {
    Write-Host "`nNo favorite photos found. This could be because:" -ForegroundColor Yellow
    Write-Host "- Photos aren't rated with 4-5 stars in Windows" -ForegroundColor Yellow
    Write-Host "- Photos don't have 'favorite' or 'favourite' tags" -ForegroundColor Yellow
    Write-Host "- The rating system varies by Windows version" -ForegroundColor Yellow
    Write-Host "`nTip: Right-click photos in File Explorer and rate them or add tags" -ForegroundColor Cyan
}