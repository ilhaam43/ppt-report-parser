# MSCO-FE PPT Report API

API Python untuk membuat Weekly dan Monthly Performance Report PPTX dari KPI serta aset PNG yang dikirim Power Automate.

Endpoint:

```text
POST /api/v1/reports/weekly-ppt
POST /api/v1/reports/monthly-ppt
```

## Batas tanggung jawab

- Mentor/deployment owner: deploy API, menyediakan HTTPS endpoint dan secret.
- Power Automate owner: menambahkan Office Script, action HTTP, penyimpanan PPT, dan attachment email pada Flow 4, Flow 6, dan Flow 7.
- API ini tidak membuka Excel dan tidak membutuhkan Microsoft Office Desktop.

## Isi folder

- `app/`: source API dan renderer PPT.
- `office-scripts/Export_Report_PPT_Assets_v2.ts`: Office Script production untuk payload schema 2.0.
- `templates/`: template PPT production.
- `local-test/`: metadata dan aset untuk pengujian endpoint secara lokal.
- `scripts/`: setup, menjalankan API, dan menguji endpoint.
- `reference-poc-windows/`: contoh workbook dan expected output untuk pembanding visual.
- `Dockerfile`: opsi deployment container.
- `API_CONTRACT.md`: kontrak request/response.
- `DEPLOYMENT_GUIDE.md`: petunjuk deploy dan verifikasi.
- `POWER_AUTOMATE_INTEGRATION.md`: node yang ditambahkan pada Flow 4 setelah API tersedia.

## Quick local test — Windows

Terminal 1:

```powershell
powershell -ExecutionPolicy Bypass -File ".\scripts\01_setup_local.ps1"
powershell -ExecutionPolicy Bypass -File ".\scripts\02_run_api_local.ps1"
```

Terminal 2:

```powershell
powershell -ExecutionPolicy Bypass -File ".\scripts\03_test_api_local.ps1"
```

Output test:

```text
local-test/output/WeeklyPerformance_API_TEST.pptx
local-test/output/MonthlyPerformance_API_TEST.pptx
```

Generator mempertahankan template 4 slide. Schema 2.0 memakai chart PNG dengan rasio slot template dan native PowerPoint table agar teks tidak gepeng atau buram. Schema 1.0 tetap diterima sebagai fallback selama migrasi.

Office Script schema 2.0 mencari posisi tabel berdasarkan nama header, bukan nomor baris tetap. Script yang sama dapat dipakai oleh weekly, custom weekly, monthly, dan custom monthly. Sumber Top 10 diprioritaskan dari `Sheet2`; nama lama `Top 10 Ticket Longest MTTR` tetap didukung untuk kompatibilitas.

Untuk mengecek renderer tanpa menyalakan API:

```powershell
.\.venv\Scripts\python.exe .\scripts\render_local_samples.py
```

Hasilnya tersedia di `local-test/output-v2`. Parameter opsional `--assets-dir` dapat dipakai untuk menguji PNG chart hasil export workbook tertentu.

Health check:

```text
GET http://127.0.0.1:8000/health
```

Swagger/OpenAPI local:

```text
http://127.0.0.1:8000/docs
```
