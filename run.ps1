# Start the three dev servers together:
#   LangGraph agent server (in-memory, LangChain/LangGraph): http://127.0.0.1:2024
#   FastAPI backend (CSV import / health):                http://127.0.0.1:8642
#   Vite frontend (React + assistant-ui):                 http://127.0.0.1:5177
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$back = Join-Path $root 'backend'
$front = Join-Path $root 'frontend'

$venvPython = Join-Path $back '.venv\Scripts\python.exe'
if (Test-Path $venvPython) {
  $py = $venvPython
  Write-Host "Using backend virtualenv Python: $py"
} else {
  $py = 'python'
  Write-Host "WARNING: backend venv not found at $venvPython; falling back to system 'python'."
}

# LangGraph dev server needs a UTF-8 Python and telemetry disabled on Windows.
$env:PYTHONUTF8 = '1'
$env:LANGCHAIN_TRACING_V2 = 'false'
$env:OTEL_SDK_DISABLED = 'true'

$langgraphExe = 'langgraph'
if (Test-Path (Join-Path $back '.venv\Scripts\langgraph.exe')) {
  $langgraphExe = Join-Path $back '.venv\Scripts\langgraph.exe'
}

Write-Host "Starting LangGraph agent server on http://127.0.0.1:2024 ..."
Start-Process -NoNewWindow -FilePath $langgraphExe `
  -ArgumentList 'dev','--no-browser','--port','2024' `
  -WorkingDirectory $back

Write-Host "Starting backend on http://127.0.0.1:8642 ..."
Start-Process -NoNewWindow -FilePath $py `
  -ArgumentList '-m','uvicorn','app.main:app','--host','127.0.0.1','--port','8642','--reload' `
  -WorkingDirectory $back

Write-Host "Starting frontend on http://127.0.0.1:5177 ..."
Start-Process -NoNewWindow -FilePath 'pnpm' `
  -ArgumentList 'dev' `
  -WorkingDirectory $front

Write-Host ""
Write-Host "LangGraph agent: http://127.0.0.1:2024"
Write-Host "Backend (CSV/health): http://127.0.0.1:8642"
Write-Host "Frontend: http://127.0.0.1:5177"
Write-Host "Press Ctrl+C in each window to stop, or close them."
