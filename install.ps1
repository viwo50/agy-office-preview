$ErrorActionPreference = "Stop"

$RepoUrl = if ($env:OFFICE_PREVIEW_REPO_URL) { $env:OFFICE_PREVIEW_REPO_URL } else { "https://github.com/viwo50/agy-office-preview.git" }
$PluginsRoot = Join-Path $HOME ".gemini\config\plugins"
$TargetDir = Join-Path $PluginsRoot "office-preview"
$TmpClone = $null

try {
    Write-Host "=== Installing Antigravity plugin: office-preview (Windows) ==="

    # 1. Check Node.js and npm
    $nodeCmd = Get-Command node -ErrorAction SilentlyContinue
    $npmCmd = Get-Command npm -ErrorAction SilentlyContinue
    if (-not $nodeCmd -or -not $npmCmd) {
        Write-Error "Node.js 18+ and npm are required. Install from https://nodejs.org or 'winget install OpenJS.NodeJS.LTS' and re-run."
    }
    $nodeVer = & $nodeCmd.Source -v
    Write-Host "Found Node.js: $nodeVer ($($nodeCmd.Source))"

    # 2. Locate plugin source
    $SrcDir = $null
    if ($PSScriptRoot) {
        $localCandidate = Join-Path $PSScriptRoot "office-preview"
        if (Test-Path $localCandidate) {
            $SrcDir = $localCandidate
        }
    }

    if (-not $SrcDir) {
        $gitCmd = Get-Command git -ErrorAction SilentlyContinue
        if (-not $gitCmd) {
            Write-Error "git is required for remote installation. Install git or run install.ps1 from a cloned repository."
        }
        $TmpClone = Join-Path ([System.IO.Path]::GetTempPath()) ("agy-office-preview-" + [System.Guid]::NewGuid().ToString("N").Substring(0, 8))
        Write-Host "Cloning repository into $TmpClone..."
        & $gitCmd.Source clone --depth 1 $RepoUrl $TmpClone
        if ($LASTEXITCODE -ne 0) {
            Write-Error "git clone failed with exit code $LASTEXITCODE"
        }
        $SrcDir = Join-Path $TmpClone "office-preview"
    }

    # 3. Sync plugin files (preserve existing node_modules if present)
    New-Item -ItemType Directory -Force -Path $PluginsRoot | Out-Null
    if (Test-Path $TargetDir) {
        Write-Host "Updating existing installation at $TargetDir..."
    } else {
        New-Item -ItemType Directory -Force -Path $TargetDir | Out-Null
    }

    Get-ChildItem -Path $SrcDir -Force | Where-Object { $_.Name -ne "node_modules" } | ForEach-Object {
        $dest = Join-Path $TargetDir $_.Name
        if ($_.PSIsContainer) {
            if (Test-Path $dest) { Remove-Item -Recurse -Force $dest }
            Copy-Item -Path $_.FullName -Destination $dest -Recurse -Force
        } else {
            Copy-Item -Path $_.FullName -Destination $dest -Force
        }
    }

    # 4. Install runtime dependencies
    Write-Host "Installing dependencies (npm install)..."
    Push-Location $TargetDir
    try {
        & $npmCmd.Source install --no-audit --no-fund
        if ($LASTEXITCODE -ne 0) {
            Write-Error "npm install failed with exit code $LASTEXITCODE"
        }
    } finally {
        Pop-Location
    }

    # 5. Check Office / LibreOffice availability
    $sofficeCandidates = @(
        $env:SOFFICE_PATH,
        (Join-Path $env:ProgramFiles "LibreOffice\program\soffice.exe"),
        (Join-Path ${env:ProgramFiles(x86)} "LibreOffice\program\soffice.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\LibreOffice\program\soffice.exe")
    ) | Where-Object { $_ -and (Test-Path $_) }

    $sofficePath = $sofficeCandidates | Select-Object -First 1
    if (-not $sofficePath) {
        $cmdSoffice = Get-Command soffice -ErrorAction SilentlyContinue
        if ($cmdSoffice) { $sofficePath = $cmdSoffice.Source }
    }

    Write-Host ""
    Write-Host "Installation complete!"
    Write-Host "Plugin directory: $TargetDir"
    Write-Host ""
    if ($sofficePath) {
        Write-Host "Found LibreOffice: $sofficePath"
        Write-Host "Full preview support enabled for Excel/CSV, PDF, Word (.docx/.doc), and PowerPoint (.pptx/.ppt)."
    } else {
        Write-Host "Note: LibreOffice was not detected."
        Write-Host "  - Native Excel (.xlsx/.xls/.csv) grid and PDF preview work out of the box (no LibreOffice needed)."
        Write-Host "  - Word/PowerPoint (.docx/.pptx) will fall back to Microsoft Office COM if installed, or install LibreOffice:"
        Write-Host "      winget install TheDocumentFoundation.LibreOffice"
    }
    Write-Host ""
    Write-Host "Next step: Open Antigravity -> Customizations -> Installed to verify 'office-preview' is active."
} finally {
    if ($TmpClone -and (Test-Path $TmpClone)) {
        Remove-Item -Recurse -Force $TmpClone -ErrorAction SilentlyContinue
    }
}
