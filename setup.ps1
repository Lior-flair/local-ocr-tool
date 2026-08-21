param(
  [string]$Python,
  [string]$VenvDir = "$PSScriptRoot\.venv"
)

$ErrorActionPreference = "Stop"

function Test-PythonExecutable([string]$Candidate) {
  if (-not $Candidate) { return $false }
  try {
    & $Candidate -c "import sys; print(sys.executable)" *> $null
    return $LASTEXITCODE -eq 0
  } catch {
    return $false
  }
}

if (-not $Python) {
  $candidates = @()
  $commands = Get-Command python, python3 -All -ErrorAction SilentlyContinue
  if ($commands) { $candidates += $commands.Source }
  foreach ($candidate in ($candidates | Select-Object -Unique)) {
    if (Test-PythonExecutable $candidate) {
      $Python = $candidate
      break
    }
  }
}

if (-not (Test-PythonExecutable $Python)) {
  throw @"
No usable Python interpreter was found.
Install Python 3.10+ from https://www.python.org/downloads/windows/ and enable "Add Python to PATH",
or run: .\setup.ps1 -Python "C:\path\to\python.exe"
"@
}

Write-Host "Using Python: $Python"
if (-not (Test-Path "$VenvDir\Scripts\python.exe")) {
  Write-Host "Creating virtual environment: $VenvDir"
  & $Python -m venv $VenvDir
  if ($LASTEXITCODE -ne 0) { throw "Failed to create virtual environment." }
}

$venvPython = "$VenvDir\Scripts\python.exe"
Write-Host "Upgrading pip..."
& $venvPython -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) { throw "Failed to upgrade pip." }

Write-Host "Installing project dependencies..."
& $venvPython -m pip install -r "$PSScriptRoot\requirements.txt"
if ($LASTEXITCODE -ne 0) { throw "Failed to install project dependencies." }

& $venvPython -c "import cv2, rapidocr, onnxruntime, docx, numpy, PIL, pypdfium2; print('Dependency check passed.')"
if ($LASTEXITCODE -ne 0) { throw "Dependencies were installed but the import check failed." }

Write-Host "Setup completed. run.ps1 will automatically use $venvPython"
