$folders = @("C:\temp\test") # Replace with your folder paths
$QuickAccess = New-Object -ComObject shell.application
$QuickAccessNamespace = $QuickAccess.Namespace("shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}")  # Namespace for Quick Access folders

foreach ($folder in $folders) {
  # Check if folder exists
 if (Test-Path $folder) {
  # Option 1: Using Get-Item
  #$folderObject = Get-Item $folder

  # Option 2: Concatenating Path
  $folderObject = New-Object -ComObject Shell.Application.Path -ArgumentList $folder

  # Attempt to pin the folder using InvokeVerb
  try {
    $folderObject.InvokeVerb("pintohome")
    Write-Host "Successfully pinned folder: $folder"
  } catch {
    Write-Warning "Failed to pin folder: $folder. Error: $_"
  }
} else {
  Write-Warning "Folder not found: $folder"
}
   else {
    Write-Warning "Folder not found: $folder"
  }
}