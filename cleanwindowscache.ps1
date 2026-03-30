# Define the paths to clean
$TempPath = "$env:LOCALAPPDATA\Temp"
$ChromeCache = "$env:LOCALAPPDATA\Google\Chrome\User Data\Default\Cache"
$TeamsCache = "$env:APPDATA\Microsoft\Teams"

Write-Host "Starting AppData Cleanup..." -ForegroundColor Cyan

# Function to safely delete items
function Safe-Delete($Path) {
    if (Test-Path $Path) {
        Write-Host "Cleaning: $Path" -ForegroundColor Yellow
        Get-ChildItem -Path $Path -Recurse | Remove-Item -Force -Recurse -ErrorAction SilentlyContinue
    }
}

# 1. Clean Local Temp folder
Safe-Delete -Path $TempPath

# 2. Clean Chrome Cache (Optional)
Safe-Delete -Path $ChromeCache

# 3. Clean Microsoft Teams Cache (Optional - common space hog)
if (Test-Path $TeamsCache) {
    $TeamsFolders = "Application Cache", "blob_storage", "Cache", "databases", "GPUCache", "IndexedDB", "Local Storage", "tmp"
    foreach ($folder in $TeamsFolders) {
        Safe-Delete -Path "$TeamsCache\$folder"
    }
}

Write-Host "Cleanup Complete!" -ForegroundColor Green