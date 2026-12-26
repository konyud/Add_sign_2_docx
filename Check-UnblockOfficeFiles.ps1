$ErrorActionPreference = 'Stop'

function Select-SourceFolder {
  try {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Choose the same source folder you will load in the app.'
    $dialog.ShowNewFolderButton = $false
    try {
      if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.SelectedPath
      }
      return $null
    } finally {
      $dialog.Dispose()
    }
  } catch {
    return Read-Host 'Enter the full path to the source folder (or leave blank to skip)'
  }
}

try {
  $root = Select-SourceFolder
  if ([string]::IsNullOrWhiteSpace($root)) {
    Write-Host 'Folder selection canceled; no files were changed.'
    exit 0
  }
  $root = (Resolve-Path -LiteralPath $root -ErrorAction Stop).Path

  $supportedExtensions = @('.doc', '.docx', '.odt', '.ppt', '.pptx', '.odp')
  $officeFiles = @(
    Get-ChildItem -LiteralPath $root -File -Recurse -ErrorAction SilentlyContinue |
      Where-Object { $supportedExtensions -contains $_.Extension.ToLowerInvariant() }
  )
  $markedFiles = @(
    foreach ($file in $officeFiles) {
      try {
        $zone = Get-Content -LiteralPath $file.FullName -Stream Zone.Identifier -Raw -ErrorAction SilentlyContinue
        if ($zone -match '(?m)^\s*ZoneId\s*=\s*3\s*$') { $file }
      } catch {
        # Filesystems without NTFS alternate data streams are treated as unmarked.
      }
    }
  )

  if ($markedFiles.Count -eq 0) {
    Write-Host 'No Mark-of-the-Web streams were found on supported Word or presentation files.'
    Write-Host 'The app will start normally.'
    exit 0
  }

  Write-Host ''
  Write-Host ("Found {0} supported Office file(s) marked as Internet downloads (ZoneId=3):" -f $markedFiles.Count)
  $shownFiles = @($markedFiles | Select-Object -First 25)
  foreach ($file in $shownFiles) { Write-Host ("  " + $file.FullName) }
  if ($markedFiles.Count -gt $shownFiles.Count) {
    Write-Host ("  ... and {0} more" -f ($markedFiles.Count - $shownFiles.Count))
  }
  Write-Host ''
  Write-Host 'Only the Zone.Identifier security stream will be removed; document contents are not edited.'
  Write-Host 'Do this only for files from sources you trust.'
  $confirmation = Read-Host 'Type YES to unblock these files before loading the same folder in the app'
  if ($confirmation -cne 'YES') {
    Write-Host 'No files were changed.'
    exit 0
  }

  $unblocked = 0
  $failed = 0
  foreach ($file in $markedFiles) {
    try {
      Unblock-File -LiteralPath $file.FullName -ErrorAction Stop
      $unblocked += 1
    } catch {
      $failed += 1
      Write-Host ("Could not unblock: {0} ({1})" -f $file.FullName, $_.Exception.Message)
    }
  }
  Write-Host ("Unblocked {0} file(s); failed: {1}." -f $unblocked, $failed)
  if ($failed -gt 0) { exit 1 }
  exit 0
} catch {
  Write-Host ("Preflight could not finish: {0}" -f $_.Exception.Message)
  exit 1
}
