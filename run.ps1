param(
  [Parameter(Mandatory=$true)][string]$InputPdf,
  [string]$OutputXlsx,
  [string]$OutputDocx,
  [ValidateSet("text","table")][string]$WordMode = "table",
  [string]$Config = "$PSScriptRoot\config.example.json",
  [string]$WorkDir = "$PSScriptRoot\work",
  [int]$Dpi = 240,
  [string]$Python,
  [string]$Node,
  [string]$Pdftoppm
)
$ErrorActionPreference = "Stop"

function Test-PythonExecutable([string]$Candidate) {
  if (-not $Candidate) { return $false }
  try {
    & $Candidate -c "import sys" *> $null
    return $LASTEXITCODE -eq 0
  } catch {
    return $false
  }
}

if (-not $Python) {
  $projectPython = "$PSScriptRoot\.venv\Scripts\python.exe"
  if (Test-PythonExecutable $projectPython) {
    $Python = $projectPython
  } else {
    $commands = Get-Command python, python3 -All -ErrorAction SilentlyContinue
    foreach ($candidate in (($commands | Select-Object -ExpandProperty Source) | Select-Object -Unique)) {
      if (Test-PythonExecutable $candidate) {
        $Python = $candidate
        break
      }
    }
  }
}

if (-not (Test-PythonExecutable $Python)) {
  throw "No usable Python interpreter found. Run .\setup.ps1 first, or pass -Python C:\path\to\python.exe"
}

$missingModules = & $Python -c "import importlib.util as u; required={'cv2':'opencv-python-headless','rapidocr':'rapidocr','onnxruntime':'onnxruntime','docx':'python-docx','numpy':'numpy','PIL':'Pillow','pypdfium2':'pypdfium2'}; print(', '.join(pkg for mod,pkg in required.items() if u.find_spec(mod) is None))"
if ($LASTEXITCODE -ne 0) { throw "Unable to inspect Python dependencies using: $Python" }
if ($missingModules) {
  throw "Missing Python packages: $missingModules. Run .\setup.ps1 to create the project environment and install requirements.txt."
}

if (-not $OutputXlsx -and -not $OutputDocx) { throw "Specify at least one of -OutputXlsx or -OutputDocx" }
if ($OutputXlsx -and -not $Node) { $Node = (Get-Command node -ErrorAction Stop).Source }
$args = @("$PSScriptRoot\ocr_pipeline.py", "table", "--input", $InputPdf, "--work-dir", $WorkDir, "--config", $Config, "--dpi", $Dpi)
if ($Pdftoppm) { $args += @("--pdftoppm", $Pdftoppm) }
& $Python @args
if ($LASTEXITCODE -ne 0) { throw "OCR pipeline failed with exit code $LASTEXITCODE" }
if ($OutputXlsx) {
  & $Node "$PSScriptRoot\build_excel.mjs" "$WorkDir\structured.json" $OutputXlsx
  if ($LASTEXITCODE -ne 0) { throw "Excel export failed with exit code $LASTEXITCODE" }
  Write-Host "Created: $OutputXlsx"
}
if ($OutputDocx) {
  if ($WordMode -eq "text") {
    & $Python "$PSScriptRoot\build_word.py" --mode text --ocr-dir "$WorkDir\ocr" --output $OutputDocx --source-name ([IO.Path]::GetFileName($InputPdf))
  } else {
    & $Python "$PSScriptRoot\build_word.py" --mode table --structured "$WorkDir\structured.json" --output $OutputDocx --source-name ([IO.Path]::GetFileName($InputPdf))
  }
  if ($LASTEXITCODE -ne 0) { throw "Word export failed with exit code $LASTEXITCODE" }
  Write-Host "Created: $OutputDocx"
}
