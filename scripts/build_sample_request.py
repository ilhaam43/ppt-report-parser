from __future__ import annotations

import base64
import argparse
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parent.parent
LOCAL_TEST = ROOT / "local-test"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build sample request MSCO-FE PPT API")
    parser.add_argument("--report-type", choices=("weekly", "monthly"), default="weekly")
    parser.add_argument("--schema-version", choices=("1.0", "2.0"), default="2.0")
    parser.add_argument("--metadata", type=Path)
    parser.add_argument("--output", type=Path)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    metadata_path = args.metadata or LOCAL_TEST / (
        (
            "sample_metadata_v2.json"
            if args.report_type == "weekly"
            else "sample_monthly_metadata_v2.json"
        )
        if args.schema_version == "2.0"
        else (
            "sample_metadata.json"
            if args.report_type == "weekly"
            else "sample_monthly_metadata.json"
        )
    )
    assets_dir = LOCAL_TEST / "sample-assets"
    output_path = args.output or LOCAL_TEST / (
        "request.generated.json"
        if args.report_type == "weekly"
        else "request.monthly.generated.json"
    )
    payload = json.loads(metadata_path.read_text(encoding="utf-8"))

    for group in ("charts", "tables"):
        for key, filename in (payload.get(group) or {}).items():
            asset_path = assets_dir / filename
            if not asset_path.exists():
                raise FileNotFoundError(f"Sample asset tidak ditemukan: {asset_path}")
            encoded = base64.b64encode(asset_path.read_bytes()).decode("ascii")
            payload[group][key] = encoded

    output_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    print(f"Sample request {args.report_type} dibuat: {output_path}")
    print(f"Ukuran: {output_path.stat().st_size / 1024 / 1024:.2f} MB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
