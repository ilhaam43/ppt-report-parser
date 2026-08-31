# Deployment Guide untuk Mentor

## Prasyarat

- Python 3.10–3.12 atau container runtime.
- HTTPS endpoint yang dapat diakses Power Automate cloud.
- Secret management untuk `PPT_API_KEY`.
- Reverse proxy/API gateway disarankan untuk TLS, request limit, dan access log.

API tidak membutuhkan Excel, PowerPoint, Poppler, atau Windows COM.

## Environment variable

```text
PPT_API_KEY=<secret-kuat>
PPT_WEEKLY_TEMPLATE_PATH=/path/TEMPLATE_FE_Weekly_Performance_Report.pptx
PPT_MONTHLY_TEMPLATE_PATH=/path/TEMPLATE_FE_Monthly_Performance_Report.pptx
MAX_REQUEST_SIZE_MB=30
MAX_ASSET_SIZE_MB=10
PPT_TEMP_DIRECTORY=/secure/temp/path
```

Jangan menyimpan secret di source control. `PPT_TEMPLATE_PATH` versi lama masih diterima sebagai alias template Weekly agar deployment sebelumnya tetap kompatibel.

## Menjalankan tanpa Docker

```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt
PPT_API_KEY='secret' .venv/bin/uvicorn app.main:app --host 0.0.0.0 --port 8000
```

Untuk Windows, gunakan script pada folder `scripts`.

## Menjalankan dengan Docker

```bash
docker build -t msco-fe-ppt-api:1.1.0 .
docker run --rm -p 8000:8000 \
  -e PPT_API_KEY='secret-kuat' \
  msco-fe-ppt-api:1.1.0
```

## Verifikasi sebelum handback

1. `GET /health` menghasilkan status `ok`, serta template Weekly dan Monthly `ready`.
2. Jalankan local/sample API test Weekly dan Monthly.
3. Kedua file PPT dapat dibuka dan mempunyai empat slide.
4. Endpoint production menggunakan HTTPS.
5. API key production sudah dibuat.
6. Power Automate network/DLP diperbolehkan mengakses hostname API.
7. Berikan kepada Power Automate owner:
   - Base URL API.
   - API key melalui kanal aman.
   - Batas request dan timeout.
   - Kontak/log reference bila request gagal.

## Upgrade dari versi Weekly-only

1. Pull branch/release terbaru.
2. Pastikan kedua file template tersedia pada container/server.
3. Tambahkan `PPT_MONTHLY_TEMPLATE_PATH` tanpa menghapus konfigurasi Weekly.
4. Build image versi baru dan jalankan smoke test kedua endpoint.
5. Pertahankan image versi sebelumnya untuk rollback.
6. Integrasikan Flow 6/7 hanya setelah endpoint Monthly berstatus sehat.

## Catatan keamanan

- Jangan log `x-api-key` atau payload base64.
- Batasi akses endpoint dengan API gateway/IP policy bila tersedia.
- Gunakan Entra ID/OAuth sebagai peningkatan dari API key jika platform server mendukung.
- Folder temporary dibuat unik per request dan dibersihkan otomatis.
- Jalankan container/process menggunakan non-root service account.
