# Start the backend (FastAPI) and the frontend (Vite) dev servers together.
#   Backend:  http://127.0.0.1:8642
#   Frontend: http://127.0.0.1:5177
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$back = Join-Path $root 'backend'
$front = Join-Path $root 'frontend'

Write-Host "Starting backend on http://127.0.0.1:8642 ..."
Start-Process -NoNewWindow -FilePath 'python' `
  -ArgumentList '-m','uvicorn','app.main:app','--host','127.0.0.1','--port','8642','--reload' `
  -WorkingDirectory $back

Write-Host "Starting frontend on http://127.0.0.1:5177 ..."
Start-Process -NoNewWindow -FilePath 'pnpm' `
  -ArgumentList 'dev' `
  -WorkingDirectory $front

Write-Host ""
Write-Host "Backend:  http://127.0.0.1:8642"
Write-Host "Frontend: http://127.0.0.1:5177"
Write-Host "Press Ctrl+C in each window to stop, or close them."
