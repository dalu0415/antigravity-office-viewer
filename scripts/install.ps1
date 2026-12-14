# Antigravity Office, HTML Viewer and Markdown Live Editor -- One-Line Windows Installer
# Usage (PowerShell 5.1+ or PowerShell 7+):
#   irm https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.ps1 | iex

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Repo = if ($env:OFFICE_VIEWER_REPO) { $env:OFFICE_VIEWER_REPO.Trim() } else { 'dalu0415/antigravity-office-viewer' }
$Ref = if ($env:OFFICE_VIEWER_REF) { $env:OFFICE_VIEWER_REF.Trim() } else { 'main' }
$ArchiveUrl = if ($env:OFFICE_VIEWER_ARCHIVE_URL) {
  $env:OFFICE_VIEWER_ARCHIVE_URL.Trim()
} elseif ($Ref -match '^v\d') {
  "https://github.com/$Repo/archive/refs/tags/$Ref.zip"
} else {
  "https://github.com/$Repo/archive/refs/heads/$Ref.zip"
}

$PluginsDir = if ($env:OFFICE_VIEWER_PLUGINS_DIR) {
  $env:OFFICE_VIEWER_PLUGINS_DIR.Trim()
} else {
  Join-Path $HOME '.gemini\config\plugins'
}
$Dest = Join-Path $PluginsDir 'office-viewer'

Write-Host ''
Write-Host '====================================================================' -ForegroundColor Cyan
Write-Host '  Antigravity Office, HTML Viewer & Markdown Live Editor v1.8.1' -ForegroundColor Cyan
Write-Host '====================================================================' -ForegroundColor Cyan

$TmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("ov-install-" + [guid]::NewGuid().ToString('N').Substring(0, 10))
$StagingDir = Join-Path $PluginsDir ("office-viewer.staging." + [guid]::NewGuid().ToString('N').Substring(0, 8))
$BackupDir = Join-Path $PluginsDir ("office-viewer.old." + [guid]::NewGuid().ToString('N').Substring(0, 8))

try {
  $SrcBundle = $null
  if ($PSScriptRoot) {
    $Candidate1 = Join-Path (Split-Path -Parent $PSScriptRoot) 'office-viewer'
    $Candidate2 = Join-Path $PSScriptRoot 'office-viewer'
    if (Test-Path -LiteralPath (Join-Path $Candidate1 'plugin.json')) {
      $SrcBundle = $Candidate1
    } elseif (Test-Path -LiteralPath (Join-Path $Candidate2 'plugin.json')) {
      $SrcBundle = $Candidate2
    }
  }

  if (-not $SrcBundle -or $env:OFFICE_VIEWER_ARCHIVE_URL) {
    New-Item -ItemType Directory -Path $TmpRoot -Force | Out-Null
    $ZipPath = Join-Path $TmpRoot 'repo.zip'
    $ExtractDir = Join-Path $TmpRoot 'extracted'
    Write-Host "[1/3] Downloading Office Viewer ($Ref)..."
    Invoke-WebRequest -UseBasicParsing -Uri $ArchiveUrl -OutFile $ZipPath
    Expand-Archive -LiteralPath $ZipPath -DestinationPath $ExtractDir -Force

    $FoundManifest = Get-ChildItem -LiteralPath $ExtractDir -Filter 'plugin.json' -Recurse -File |
      Where-Object { Test-Path -LiteralPath (Join-Path $_.DirectoryName 'server\server.mjs') } |
      Select-Object -First 1
    if (-not $FoundManifest) {
      throw "Downloaded archive did not contain a prebuilt office-viewer/plugin.json + server/server.mjs bundle."
    }
    $SrcBundle = $FoundManifest.DirectoryName
  } else {
    Write-Host "[1/3] Using local prebuilt bundle at: $SrcBundle"
  }

  Write-Host "[2/3] Staging clean runtime bundle into: $Dest"
  New-Item -ItemType Directory -Path $PluginsDir -Force | Out-Null
  New-Item -ItemType Directory -Path $StagingDir -Force | Out-Null

  foreach ($file in @('plugin.json', 'mcp_config.json', 'LICENSE', 'README.md')) {
    $srcFile = Join-Path $SrcBundle $file
    if (Test-Path -LiteralPath $srcFile) {
      Copy-Item -LiteralPath $srcFile -Destination (Join-Path $StagingDir $file) -Force
    }
  }
  foreach ($dir in @('assets', 'server', 'ui')) {
    $srcSub = Join-Path $SrcBundle $dir
    if (-not (Test-Path -LiteralPath $srcSub)) {
      throw "Missing required bundle directory: $dir"
    }
    Copy-Item -LiteralPath $srcSub -Destination (Join-Path $StagingDir $dir) -Recurse -Force
  }

  foreach ($req in @('server\server.mjs', 'ui\docx-viewer.html', 'ui\xlsx-viewer.html', 'ui\ppt-viewer.html', 'ui\md-viewer.html', 'ui\html-viewer.html')) {
    if (-not (Test-Path -LiteralPath (Join-Path $StagingDir $req))) {
      throw "Bundle integrity check failed: missing $req"
    }
  }

  $hadExisting = Test-Path -LiteralPath $Dest
  $swappedCleanly = $false
  if ($hadExisting) {
    try {
      Move-Item -LiteralPath $Dest -Destination $BackupDir -Force
      Move-Item -LiteralPath $StagingDir -Destination $Dest -Force
      Remove-Item -LiteralPath $BackupDir -Recurse -Force -ErrorAction SilentlyContinue
      $swappedCleanly = $true
    } catch {
      if ((Test-Path -LiteralPath $BackupDir) -and -not (Test-Path -LiteralPath $Dest)) {
        Move-Item -LiteralPath $BackupDir -Destination $Dest -Force -ErrorAction SilentlyContinue
      }
      # Fallback: Antigravity Desktop is currently open and holds a cwd handle on $Dest.
      # Sync all files in-place and remove stale files not present in the new bundle!
      Copy-Item -Path (Join-Path $StagingDir '*') -Destination $Dest -Recurse -Force
      $validRel = @{}
      Get-ChildItem -LiteralPath $StagingDir -Recurse -File | ForEach-Object {
        $rel = $_.FullName.Substring($StagingDir.Length).TrimStart('\', '/').ToLowerInvariant()
        $validRel[$rel] = $true
      }
      Get-ChildItem -LiteralPath $Dest -Recurse -File | ForEach-Object {
        $rel = $_.FullName.Substring($Dest.Length).TrimStart('\', '/').ToLowerInvariant()
        if (-not $validRel.ContainsKey($rel)) {
          Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue
        }
      }
      $swappedCleanly = $true
    }
  } else {
    Move-Item -LiteralPath $StagingDir -Destination $Dest -Force
    $swappedCleanly = $true
  }

  if (-not $swappedCleanly) {
    throw "Failed to install bundle to $Dest"
  }

  Write-Host "[3/3] Checking environment & validating plugin..."
  $agyCmd = Get-Command agy -ErrorAction SilentlyContinue
  if ($agyCmd) {
    & $agyCmd.Source plugin validate $Dest --strict
  } else {
    Write-Host "      (agy CLI not in PATH; skipped CLI validation -- Antigravity Desktop will discover the plugin automatically.)" -ForegroundColor DarkGray
  }

  Write-Host ''
  Write-Host 'SUCCESS! Installed Office Viewer v1.8.1 to:' -ForegroundColor Green
  Write-Host "  $Dest"
  Write-Host ''
  Write-Host 'Next steps:'
  Write-Host '  1. Open Antigravity Desktop (or restart Office Viewer under Customizations -> Installed if already open).'
  Write-Host '  2. Click any .docx / .doc / .xlsx / .xlsm / .xls / .pptx / .ppt / .html / .htm / .md file to preview or live-edit in the side panel!'
  Write-Host ''
} finally {
  if (Test-Path -LiteralPath $TmpRoot) {
    Remove-Item -LiteralPath $TmpRoot -Recurse -Force -ErrorAction SilentlyContinue
  }
  if (Test-Path -LiteralPath $StagingDir) {
    Remove-Item -LiteralPath $StagingDir -Recurse -Force -ErrorAction SilentlyContinue
  }
}
