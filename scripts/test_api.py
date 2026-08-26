from __future__ import annotations

import argparse
import json
import urllib.error
import urllib.request
from pathlib import Path


ROOT = Path(__file__).resolve().parent.parent
DEFAULT_REQUEST = ROOT / "local-test" / "request.generated.json"
DEFAULT_OUTPUT = ROOT / "local-test" / "output" / "WeeklyPerformance_API_TEST.pptx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Test MSCO-FE PPT API")
    parser.add_argument("--url", default="http://127.0.0.1:8000/api/v1/reports/weekly-ppt")
    parser.add_argument("--api-key", default="local-test-key")
    parser.add_argument("--request", type=Path, default=DEFAULT_REQUEST)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if not args.request.exists():
        raise FileNotFoundError(
            f"Request belum ada: {args.request}. Jalankan scripts/build_sample_request.py terlebih dahulu."
        )

    request = urllib.request.Request(
        args.url,
        data=args.request.read_bytes(),
        method="POST",
        headers={
            "Content-Type": "application/json",
            "x-api-key": args.api_key,
        },
    )

    try:
        with urllib.request.urlopen(request, timeout=120) as response:
            result = response.read()
            content_type = response.headers.get("Content-Type", "")
            if "presentationml.presentation" not in content_type:
                raise RuntimeError(f"Response bukan PPTX. Content-Type: {content_type}")
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"API mengembalikan HTTP {exc.code}: {detail}") from exc

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_bytes(result)
    print(f"SUCCESS: {args.output}")
    print(f"Ukuran PPT: {len(result) / 1024:.1f} KB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
