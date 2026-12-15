# Script chạy toàn bộ pipeline CS330 Đề tài 22 ở chế độ Local (từ Generator -> F01 -> F02-F04 -> Pytest -> Dashboard)
$ErrorActionPreference = "Stop"
Set-Location "E:\CS330_261IS33002_Nhom22_Project22"
$py = ".\.venv\Scripts\python.exe"

Write-Host "[1/5] Sinh du lieu mau data_sample (5.000 clicks)..." -ForegroundColor Cyan
& $py -m generator.generate_data --scale sample --seed 42 --output data_sample --batch-size 2500 --rate 100

Write-Host "[2/5] Chay F01 (Ingestion, Cleaning & Quarantine)..." -ForegroundColor Cyan
& $py -m src.jobs.f01_ingest_clean --input data_sample --mode local

Write-Host "[3/5] Chay F02-F04 (Funnel, Net Revenue, High-View Low-Conversion)..." -ForegroundColor Cyan
& $py -m src.jobs.f02_f04_analytics --mode local --ground-truth data_sample/ground_truth.json --min-view-sessions 100

Write-Host "[4/5] Chay bo kiem thu tu dong pytest (6 tests)..." -ForegroundColor Cyan
& .\.venv\Scripts\pytest.exe -v

Write-Host "[5/5] Khoi chay Streamlit Dashboard tai http://localhost:8501 ..." -ForegroundColor Green
& .\.venv\Scripts\streamlit.exe run src\dashboard\app.py
