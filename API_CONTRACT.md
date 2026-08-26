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

Response sukses:

```text
HTTP 200
Content-Type: application/vnd.openxmlformats-officedocument.presentationml.presentation
Content-Disposition: attachment; filename="...pptx"
```

Body response adalah binary PPTX dan dapat langsung dipakai sebagai `File Content` pada action OneDrive `Create file`.

Error umum:

- `401`: API key salah/tidak ada.
- `413`: request atau asset terlalu besar.
- `422`: schema, base64, atau PNG tidak valid.
- `500`: template/renderer gagal.
- `503`: API key server belum dikonfigurasi.
