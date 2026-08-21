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
if (-not $Python) { $Python = (Get-Command python -ErrorAction Stop).Source }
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
