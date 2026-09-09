from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LOCAL_TEST = ROOT / "local-test"
DEFAULT_ASSETS = LOCAL_TEST / "sample-assets"
TEMPLATES = ROOT / "templates"

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app.renderer import render_monthly_ppt, render_weekly_ppt


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render sample weekly dan monthly PPT tanpa menjalankan HTTP API"
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=LOCAL_TEST / "output-v2",
    )
    parser.add_argument(
        "--assets-dir",
        type=Path,
        default=DEFAULT_ASSETS,
        help="Folder PNG chart. Nama file mengikuti metadata sample v2.",
    )
    return parser.parse_args()


def load_payload(metadata_name: str, assets_dir: Path) -> dict:
    metadata_path = LOCAL_TEST / metadata_name
    payload = json.loads(metadata_path.read_text(encoding="utf-8"))
    for group_name in ("charts", "tables"):
        for key, file_name in (payload.get(group_name) or {}).items():
            asset_path = assets_dir / file_name
            if not asset_path.exists():
                raise FileNotFoundError(f"Sample asset tidak ditemukan: {asset_path}")
            payload[group_name][key] = str(asset_path)
    return payload


def main() -> int:
    args = parse_args()
    output_dir = args.output_dir.resolve()
    assets_dir = args.assets_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    weekly_payload = load_payload("sample_metadata_v2.json", assets_dir)
    monthly_payload = load_payload("sample_monthly_metadata_v2.json", assets_dir)

    weekly_output = output_dir / weekly_payload["output_file_name"]
    monthly_output = output_dir / monthly_payload["output_file_name"]

    render_weekly_ppt(
        weekly_payload,
        TEMPLATES / "TEMPLATE_FE_Weekly_Performance_Report.pptx",
        weekly_output,
    )
    render_monthly_ppt(
        monthly_payload,
        TEMPLATES / "TEMPLATE_FE_Monthly_Performance_Report.pptx",
        monthly_output,
    )

    print(f"Weekly : {weekly_output}")
    print(f"Monthly: {monthly_output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
