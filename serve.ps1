$env:PATH = "C:\Users\sandra.george\node18\node-v18.20.8-win-x64;$env:PATH"
if (Test-Path "D:\keka-test\keka-proxy.js") {
  $proxyListening = Get-NetTCPConnection -LocalPort 3001 -State Listen -ErrorAction SilentlyContinue
  if (-not $proxyListening) {
    Write-Host "Starting local Keka dev proxy (https://localhost:3001)..." -ForegroundColor Cyan
    Start-Process -FilePath "C:\Users\sandra.george\node18\node-v18.20.8-win-x64\node.exe" -ArgumentList "D:\keka-test\keka-proxy.js" -WindowStyle Hidden
  }
}
gulp serve @args
