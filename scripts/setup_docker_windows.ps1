# Script hỗ trợ kiểm tra và hoàn tất cài đặt WSL2 + Docker Desktop trên Windows
# Chạy bằng PowerShell với quyền Administrator (Run as Administrator)

Write-Host "=== Kiem tra WSL2 va Docker Desktop cho CS330 Project 22 ===" -ForegroundColor Cyan

# 1. Cài đặt / kích hoạt WSL2
$wslCheck = wsl --status 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Host "[1/3] Dang kich hoat WSL2 (co the can khoi dong lai may sau khi xong)..." -ForegroundColor Yellow
    wsl --install --no-distribution
} else {
    Write-Host "[1/3] WSL2 da san sang." -ForegroundColor Green
}

# 2. Cài đặt Docker Desktop nếu chưa có
$dockerExe = "C:\Program Files\Docker\Docker\Docker Desktop.exe"
if (-not (Test-Path $dockerExe)) {
    Write-Host "[2/3] Dang cai dat Docker Desktop qua winget..." -ForegroundColor Yellow
    winget install -e --id Docker.DockerDesktop --accept-package-agreements --accept-source-agreements
} else {
    Write-Host "[2/3] Docker Desktop da duoc cai dat." -ForegroundColor Green
}

# 3. Khởi chạy Docker Desktop và kiểm tra Docker Engine
if (Test-Path $dockerExe) {
    Write-Host "[3/3] Dang khoi dong Docker Desktop..." -ForegroundColor Cyan
    Start-Process $dockerExe
    Write-Host "Hay cho bieu tuong ca voi Docker dung yen o goc duoi ben phai, sau do chay:" -ForegroundColor Cyan
    Write-Host "  cd D:\CS330_261IS33002_Nhom22_Project22" -ForegroundColor White
    Write-Host "  docker compose up -d --build" -ForegroundColor White
    Write-Host "  docker exec cs330_spark_app python -m src.smoke_test --mode docker" -ForegroundColor White
}
