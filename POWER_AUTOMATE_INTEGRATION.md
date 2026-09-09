# Integrasi Flow 4-7 Setelah API Selesai Deploy

Gunakan Office Script `office-scripts/Export_Report_PPT_Assets_v2.ts` yang sama pada:

- Flow 4: Weekly otomatis
- Flow 5: Custom Weekly
- Flow 6: Monthly otomatis
- Flow 7: Custom Monthly

Script mendeteksi posisi tabel secara dinamis dan mengirim `schema_version: 2.0` dengan `table_data`. Setelah mengganti isi script, pilih ulang script pada action Run script. Jika designer masih menyimpan schema parameter lama, hapus lalu tambahkan ulang action Run script tersebut.

Tambahkan node setelah `Write Weekly Report`:

```text
Write Weekly Report
└── Export Weekly PPT Assets        (Excel Online — Run script)
    └── Compose PPT Request
        └── Generate Weekly PPT     (HTTP POST)
            └── Create Weekly PPT File
                ├── Get Weekly Excel Content
                ├── Get Weekly PPT Content
                └── Send Weekly Report Email
```

## HTTP action

```text
Method: POST
URI: <URL dari mentor>/api/v1/reports/weekly-ppt
```

Headers:

```json
{
  "Content-Type": "application/json",
  "x-api-key": "<secret dari mentor>"
}
```

Body:

```powerautomate
outputs('Compose_PPT_Request')
```

Aktifkan `Secure Inputs` dan `Secure Outputs` pada action HTTP.

## Simpan response sebagai PPT

Pada OneDrive `Create file`:

```text
File Name: nama file `.pptx`
File Content: body('Generate_Weekly_PPT')
```

Response API memang berupa binary PPTX, sehingga tidak perlu `base64ToBinary()`.

## Informasi yang harus diterima dari mentor

- URL HTTPS endpoint.
- API key production.
- Konfirmasi bahwa `/health` berstatus `ok`.
- Batas request dan timeout.
- Konfirmasi bahwa hostname tidak diblokir firewall/DLP Power Platform.

## Integrasi Flow 6 — Monthly otomatis

Tambahkan setelah `Write Monthly Report`:

```text
Write Monthly Report
└── Export Monthly PPT Assets
    └── Compose Monthly PPT Request
        └── Generate Monthly PPT
            └── Create Monthly PPT File
                ├── Get Monthly Excel Content
                ├── Get Monthly PPT Content
                └── Send Monthly Report Email
```

HTTP action:

```text
Method: POST
URI: <URL dari mentor>/api/v1/reports/monthly-ppt
```

Headers menggunakan API key yang sama seperti Weekly. Body menggunakan output Compose Monthly dengan `report_type` bernilai `MONTHLY`.

Aktifkan `Secure Inputs` dan `Secure Outputs`. Terapkan pola fallback Excel-only jika endpoint PPT gagal agar report utama tetap terkirim.

## Integrasi Flow 7 — Custom Monthly

Gunakan endpoint Monthly yang sama. Perbedaannya hanya nilai `period_label`, `period_short`, `month_label`, dan nama file yang berasal dari input periode custom.

Jangan mengirim payload Monthly ke endpoint Weekly atau sebaliknya karena validasi `report_type` akan menolak request tersebut dengan HTTP 422.

## Pemeriksaan payload sebelum HTTP

Tambahkan Compose sementara tepat setelah action export dan periksa hasil run. Output yang benar harus memuat:

```json
{
  "schema_version": "2.0",
  "table_data": {
    "all_ticket": {},
    "down_ticket": {},
    "long_contributor": {},
    "pending_category": {},
    "travel_summary": {},
    "sla_summary": {},
    "top10": {}
  }
}
```

Jika output hanya mempunyai `tables`, Flow masih menggunakan script schema 1.0 dan renderer akan memakai gambar tabel sebagai fallback.
