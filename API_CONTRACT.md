# API Contract

## Health check

```http
GET /health
```

Tidak memerlukan API key.

## Generate Weekly PPT

```http
POST /api/v1/reports/weekly-ppt
Content-Type: application/json
x-api-key: <secret>
```

Request mengikuti `local-test/sample_metadata.json`, tetapi semua nilai pada `charts` dan `tables` harus diganti menjadi PNG base64 atau data URI PNG.

Field wajib:

- `period_label`
- `period_short`
- `week_label`
- `output_file_name`
- `kpi`
- `sla`
- `narrative`
- enam gambar pada `charts`
- tujuh gambar pada `tables`

`report_type` harus bernilai `WEEKLY`.

## Generate Monthly PPT

```http
POST /api/v1/reports/monthly-ppt
Content-Type: application/json
x-api-key: <secret>
```

Request mengikuti `local-test/sample_monthly_metadata.json`. Seluruh nilai pada `charts` dan `tables` harus berupa PNG base64 atau data URI PNG.

Field wajib:

- `report_type` dengan nilai `MONTHLY`
- `period_label`
- `period_short`
- `output_file_name`
- `kpi`
- `sla`
- `narrative`
- enam gambar pada `charts`
- tujuh gambar pada `tables`

Field `month_label` bersifat opsional. Jika tidak diberikan, header report menggunakan `period_short`.

Response sukses:

```text
HTTP 200
Content-Type: application/vnd.openxmlformats-officedocument.presentationml.presentation
Content-Disposition: attachment; filename="...pptx"
```

Untuk kedua endpoint, body response adalah binary PPTX dan dapat langsung dipakai sebagai `File Content` pada action OneDrive `Create file`.

Error umum:

- `401`: API key salah/tidak ada.
- `413`: request atau asset terlalu besar.
- `422`: schema, base64, atau PNG tidak valid.
- `500`: template/renderer gagal.
- `503`: API key server belum dikonfigurasi.
