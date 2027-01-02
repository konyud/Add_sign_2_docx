param(
  [Parameter(Mandatory = $true)]
  [string]$ManifestPath,

  [string]$RootPath = ''
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$OutputEncoding = [Console]::OutputEncoding

function Write-Result {
  param([hashtable]$Result)
  [Console]::Out.WriteLine((ConvertTo-Json -InputObject $Result -Compress -Depth 6))
}

try {
  Add-Type -AssemblyName System.Windows.Forms
  $manifest = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
  $entries = @($manifest.files)
  if ($entries.Count -eq 0) {
    Write-Result @{ status = 'empty'; markedCount = 0; unblockedCount = 0; failedCount = 0; missingCount = 0; files = @() }
    exit 0
  }

  $selectedFolderPath = $RootPath
  if ([string]::IsNullOrWhiteSpace($selectedFolderPath)) {
    $folderDialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $folderDialog.Description = 'Выберите ту же папку, которая выбрана в приложении.'
    $folderDialog.ShowNewFolderButton = $false
    try {
      $folderDialogResult = $folderDialog.ShowDialog()
      if ($folderDialogResult -eq [System.Windows.Forms.DialogResult]::OK) {
        $selectedFolderPath = $folderDialog.SelectedPath
      }
    } finally {
      $folderDialog.Dispose()
    }
    if ($folderDialogResult -ne [System.Windows.Forms.DialogResult]::OK) {
      Write-Result @{ status = 'cancelled'; markedCount = 0; unblockedCount = 0; failedCount = 0; missingCount = 0; files = @() }
      exit 0
    }
  }

  $rootPath = (Resolve-Path -LiteralPath $selectedFolderPath -ErrorAction Stop).Path
  $rootName = Split-Path -Path $rootPath -Leaf
  $expectedRootName = [string]$manifest.rootName
  if ($expectedRootName -and -not [string]::Equals($rootName, $expectedRootName, [System.StringComparison]::OrdinalIgnoreCase)) {
    [void][System.Windows.Forms.MessageBox]::Show(
      ("Выбрана не та папка, что загружена в приложение.`nВ приложении: {0}`nВыбрана: {1}`nФайлы не изменены." -f $expectedRootName, $rootName),
      'Папка не совпадает',
      [System.Windows.Forms.MessageBoxButtons]::OK,
      [System.Windows.Forms.MessageBoxIcon]::Warning
    )
    Write-Result @{ status = 'folder-mismatch'; rootName = $rootName; markedCount = 0; unblockedCount = 0; failedCount = 0; missingCount = $entries.Count; files = @() }
    exit 0
  }

  $rootFullPath = [System.IO.Path]::GetFullPath($rootPath)
  if (-not $rootFullPath.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
    $rootFullPath += [System.IO.Path]::DirectorySeparatorChar
  }
  $supportedExtensions = @('.doc', '.docx', '.odt', '.ppt', '.pptx', '.odp')
  $markedFiles = @()
  $missingCount = 0

  foreach ($entry in $entries) {
    $relativePath = [string]$entry.path
    if ([string]::IsNullOrWhiteSpace($relativePath)) { throw 'The selected file list contains an empty path.' }
    $relativePath = $relativePath.Replace('/', [System.IO.Path]::DirectorySeparatorChar)
    if ([System.IO.Path]::IsPathRooted($relativePath) -or $relativePath.Contains(':') -or $relativePath -match '(^|[\\/])\.\.?([\\/]|$)') {
      throw 'The selected file list contains an unsafe path.'
    }
    if ($supportedExtensions -notcontains [System.IO.Path]::GetExtension($relativePath).ToLowerInvariant()) { continue }

    $fullPath = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($rootFullPath, $relativePath))
    if (-not $fullPath.StartsWith($rootFullPath, [System.StringComparison]::OrdinalIgnoreCase)) {
      throw 'The selected file list contains a path outside the chosen folder.'
    }
    if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
      $missingCount += 1
      continue
    }

    $expectedSize = [long]$entry.size
    $actualFile = Get-Item -LiteralPath $fullPath -ErrorAction Stop
    if ($actualFile.Length -ne $expectedSize) {
      $missingCount += 1
      continue
    }
    $expectedLastModified = [long]$entry.lastModified
    if ($expectedLastModified -gt 0) {
      $actualLastModified = [long]([System.DateTimeOffset]$actualFile.LastWriteTimeUtc).ToUnixTimeMilliseconds()
      if ([Math]::Abs($actualLastModified - $expectedLastModified) -gt 2000) {
        $missingCount += 1
        continue
      }
    }

    $zone = Get-Content -LiteralPath $fullPath -Stream Zone.Identifier -Raw -ErrorAction SilentlyContinue
    if ($zone -match '(?m)^\s*ZoneId\s*=\s*3\s*$') {
      $markedFiles += [pscustomobject]@{ RelativePath = $relativePath; FullPath = $fullPath }
    }
  }

  if ($markedFiles.Count -eq 0) {
    Write-Result @{ status = 'none'; rootName = $rootName; markedCount = 0; unblockedCount = 0; failedCount = 0; missingCount = $missingCount; files = @() }
    exit 0
  }

  $visibleNames = @($markedFiles | Select-Object -First 12 | ForEach-Object { $_.RelativePath })
  $nameList = $visibleNames -join "`n"
  if ($markedFiles.Count -gt $visibleNames.Count) {
    $nameList += "`n... and {0} more" -f ($markedFiles.Count - $visibleNames.Count)
  }
  $confirmationText = @(
    ("Среди выбранных файлов Office найдены файлы с отметкой «Скачано из Интернета» (ZoneId=3): {0}." -f $markedFiles.Count),
    '',
    $nameList,
    '',
    'Снимайте отметку только у файлов из источников, которым доверяете. Содержимое документов не меняется.',
    'Снять отметку у этих файлов?'
  ) -join "`n"
  $decision = [System.Windows.Forms.MessageBox]::Show(
    $confirmationText,
    'Найдена интернет-отметка',
    [System.Windows.Forms.MessageBoxButtons]::YesNo,
    [System.Windows.Forms.MessageBoxIcon]::Warning,
    [System.Windows.Forms.MessageBoxDefaultButton]::Button2
  )
  if ($decision -ne [System.Windows.Forms.DialogResult]::Yes) {
    Write-Result @{ status = 'declined'; rootName = $rootName; markedCount = $markedFiles.Count; unblockedCount = 0; failedCount = 0; missingCount = $missingCount; files = @($markedFiles | ForEach-Object { $_.RelativePath }) }
    exit 0
  }

  $unblockedCount = 0
  $failedCount = 0
  foreach ($file in $markedFiles) {
    try {
      Unblock-File -LiteralPath $file.FullPath -ErrorAction Stop
      $unblockedCount += 1
    } catch {
      $failedCount += 1
    }
  }
  $status = if ($failedCount -gt 0) { 'partial' } else { 'unblocked' }
  Write-Result @{ status = $status; rootName = $rootName; markedCount = $markedFiles.Count; unblockedCount = $unblockedCount; failedCount = $failedCount; missingCount = $missingCount; files = @($markedFiles | ForEach-Object { $_.RelativePath }) }
} catch {
  Write-Result @{ status = 'error'; message = $_.Exception.Message; markedCount = 0; unblockedCount = 0; failedCount = 0; missingCount = 0; files = @() }
}
