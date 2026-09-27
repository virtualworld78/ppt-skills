# Build dist\sititech-pptx.zip (validates SKILL.md, runs tests, zips the skill folder).
# Usage: .\tools\package_skill.ps1 [-SkipTests]
param([switch]$SkipTests)
$root = Split-Path -Parent $PSScriptRoot
$py = Join-Path $root ".venv\Scripts\python.exe"
if (-not (Test-Path $py)) { $py = "python" }
$argsList = @((Join-Path $PSScriptRoot "package_skill.py"))
if ($SkipTests) { $argsList += "--skip-tests" }
& $py @argsList
exit $LASTEXITCODE
