from __future__ import annotations

import base64
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parent.parent
LOCAL_TEST = ROOT / "local-test"


def main() -> int:
    metadata_path = LOCAL_TEST / "sample_metadata.json"
    assets_dir = LOCAL_TEST / "sample-assets"
    output_path = LOCAL_TEST / "request.generated.json"
    payload = json.loads(metadata_path.read_text(encoding="utf-8"))

    for group in ("charts", "tables"):
        for key, filename in payload[group].items():
            asset_path = assets_dir / filename
            if not asset_path.exists():
                raise FileNotFoundError(f"Sample asset tidak ditemukan: {asset_path}")
            encoded = base64.b64encode(asset_path.read_bytes()).decode("ascii")
            payload[group][key] = encoded

    output_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    print(f"Sample request dibuat: {output_path}")
    print(f"Ukuran: {output_path.stat().st_size / 1024 / 1024:.2f} MB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
