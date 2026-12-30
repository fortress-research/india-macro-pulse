# India Macro Pulse — Daily Local Pipeline Refresh (India IP)
# Updates data/macro.duckdb, recomputes Gold, and regenerates dist/data/*.json in place.
# No need to restart the HTTP server — browsers automatically load the fresh JSON.

param(
    [ValidateSet("daily", "backfill")]
    [string]$Mode = "daily",
    [switch]$Force
)

$ErrorActionPreference = "Continue"
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$PythonExe = Join-Path $RepoRoot ".venv\Scripts\python.exe"
$LogDir = Join-Path $RepoRoot "logs"
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null

$DateTag = Get-Date -Format "yyyy-MM-dd"
$LogFile = Join-Path $LogDir "daily_refresh_$DateTag.log"

Set-Location $RepoRoot
$ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
Add-Content -Path $LogFile -Value "=================================================================="
Add-Content -Path $LogFile -Value "[$ts] Starting India Macro Pulse refresh (mode=$Mode, force=$Force)"

$ArgsList = @("-m", "src.run_pipeline", "--mode", $Mode)
if ($Force) { $ArgsList += "--force" }

& $PythonExe @ArgsList *>> $LogFile
$ExitCode = $LASTEXITCODE

# Always guarantee dist/data/*.json reflects the latest DuckDB Gold state
& $PythonExe -m src.exporters.build_json *>> $LogFile

# Auto-publish fresh Indian-IP dist/data/*.json to GitHub Pages so the live team URL stays updated
$GitExe = "C:\Users\Fortress Intern\AppData\Local\Programs\Git\cmd\git.exe"
if (-not (Test-Path $GitExe)) {
    $cmdGit = Get-Command git -ErrorAction SilentlyContinue
    if ($cmdGit) { $GitExe = $cmdGit.Source }
}
if ($GitExe -and (Test-Path $GitExe)) {
    & $GitExe add dist/data *>> $LogFile
    & $GitExe diff --cached --quiet -- dist/data
    if ($LASTEXITCODE -ne 0) {
        $pubTs = Get-Date -Format "yyyy-MM-dd HH:mm IST"
        & $GitExe commit -m "data: automated India-IP refresh ($pubTs)" -- dist/data *>> $LogFile
        & $GitExe push origin main *>> $LogFile
        Add-Content -Path $LogFile -Value "[$pubTs] Published fresh dist/data to GitHub Pages (origin/main)"
    }
}

$tsEnd = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
Add-Content -Path $LogFile -Value "[$tsEnd] Refresh finished (exit_code=$ExitCode)"
exit $ExitCode
