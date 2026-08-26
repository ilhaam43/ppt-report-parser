# Pesan Handover ke Mentor

Mas, saya sudah menyiapkan package Python API untuk generate Weekly Performance Report PPT. Renderer dan template sudah diuji secara lokal melalui endpoint HTTP dan berhasil menghasilkan PPT empat slide.

Mohon dibantu:

1. Deploy package ini ke server menggunakan petunjuk `DEPLOYMENT_GUIDE.md`.
2. Menyediakan endpoint HTTPS untuk `POST /api/v1/reports/weekly-ppt`.
3. Menyiapkan API key atau authentication production.
4. Memastikan endpoint dapat diakses dari Power Automate dan tidak diblokir firewall/DLP.
5. Mengembalikan URL endpoint, API key melalui kanal aman, serta batas request/timeout.

Untuk menguji sebelum deploy, jalankan urutan script `01_setup_local.ps1`, `02_run_api_local.ps1`, dan `03_test_api_local.ps1`. Setelah endpoint tersedia, integrasi node Office Script dan HTTP di Flow 4 akan saya lanjutkan sendiri.
