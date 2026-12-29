# India Macro Pulse — Local Office Static Dashboard Server
# Serves dist/ on 0.0.0.0:8000 (accessible via http://localhost:8000 and http://<LAN-IP>:8000)

$ErrorActionPreference = "Continue"
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$PythonExe = Join-Path $RepoRoot ".venv\Scripts\python.exe"
$LogDir = Join-Path $RepoRoot "logs"
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
$LogFile = Join-Path $LogDir "office_serve.log"

Set-Location $RepoRoot
$ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
Add-Content -Path $LogFile -Value "[$ts] Starting India Macro Pulse server on http://0.0.0.0:8000 (dist/)"

& $PythonExe -m http.server 8000 --bind 0.0.0.0 --directory dist *>> $LogFile
