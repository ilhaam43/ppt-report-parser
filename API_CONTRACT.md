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

Request production mengikuti `local-test/sample_metadata_v2.json`. Seluruh nilai pada `charts` harus berupa PNG base64 atau data URI PNG. Data tabel dikirim melalui `table_data` dan dirender sebagai native PowerPoint table.

Field wajib:

- `period_label`
- `period_short`
- `week_label`
- `output_file_name`
- `kpi`
- `sla`
- `narrative`
- enam gambar pada `charts`
- tujuh struktur tabel pada `table_data`

`report_type` harus bernilai `WEEKLY`.

## Generate Monthly PPT

```http
POST /api/v1/reports/monthly-ppt
Content-Type: application/json
x-api-key: <secret>
```

Request mengikuti `local-test/sample_monthly_metadata_v2.json`. Seluruh nilai pada `charts` harus berupa PNG base64 atau data URI PNG. Data tabel dikirim melalui `table_data`.

Field wajib:

- `report_type` dengan nilai `MONTHLY`
- `period_label`
- `period_short`
- `output_file_name`
- `kpi`
- `sla`
- `narrative`
- enam gambar pada `charts`
- tujuh struktur tabel pada `table_data`

Field `month_label` bersifat opsional. Jika tidak diberikan, header report menggunakan `period_short`.

Payload schema `1.0` yang memakai tujuh gambar pada `tables` tetap didukung selama masa transisi. Schema `2.0` direkomendasikan karena tabel lebih tajam, dapat diedit, dan payload lebih kecil.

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
