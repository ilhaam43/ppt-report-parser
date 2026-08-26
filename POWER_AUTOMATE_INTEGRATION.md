# Integrasi ke Flow 4 Setelah API Selesai Deploy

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
