# Pesan Handover ke Mentor

Mas, package Python API sudah dikembangkan untuk generate Weekly dan Monthly Performance Report PPT. Endpoint Weekly tetap dipertahankan dan endpoint Monthly ditambahkan secara terpisah. Keduanya sudah diuji secara lokal dan berhasil menghasilkan PPT empat slide.

Mohon dibantu:

1. Deploy package ini ke server menggunakan petunjuk `DEPLOYMENT_GUIDE.md`.
2. Menyediakan endpoint HTTPS untuk `POST /api/v1/reports/weekly-ppt` dan `POST /api/v1/reports/monthly-ppt`.
3. Menyiapkan API key atau authentication production.
4. Memastikan endpoint dapat diakses dari Power Automate dan tidak diblokir firewall/DLP.
5. Mengembalikan URL endpoint, API key melalui kanal aman, serta batas request/timeout.

Untuk menguji sebelum deploy, jalankan urutan script `01_setup_local.ps1`, `02_run_api_local.ps1`, dan `03_test_api_local.ps1`. Script terakhir menguji Weekly dan Monthly. Setelah endpoint tersedia, integrasi Flow 4 serta Flow 6/7 akan saya lanjutkan sendiri.
