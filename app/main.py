from __future__ import annotations

import base64
import binascii
import hmac
import logging
import re
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Callable

from fastapi import FastAPI, Header, HTTPException, Request, status
from fastapi.responses import JSONResponse, Response
from PIL import Image

from .config import settings
from .models import MonthlyPptRequest, WeeklyPptRequest
from .renderer import render_monthly_ppt, render_weekly_ppt


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s %(message)s",
)
logger = logging.getLogger("msco_fe_ppt_api")

PPTX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
SAFE_FILENAME = re.compile(r"[^A-Za-z0-9._-]+")

app = FastAPI(
    title=settings.app_name,
    version=settings.app_version,
    docs_url="/docs",
    redoc_url=None,
)


@app.middleware("http")
async def limit_request_size(request: Request, call_next):
    content_length = request.headers.get("content-length")
    limit_bytes = settings.max_request_size_mb * 1024 * 1024
    if content_length:
        try:
            if int(content_length) > limit_bytes:
                return JSONResponse(
                    status_code=status.HTTP_413_REQUEST_ENTITY_TOO_LARGE,
                    content={"detail": f"Request melebihi batas {settings.max_request_size_mb} MB"},
                )
        except ValueError:
            return JSONResponse(status_code=400, content={"detail": "Content-Length tidak valid"})
    return await call_next(request)


def _authorize(x_api_key: str | None) -> None:
    if not settings.api_key:
        raise HTTPException(status_code=503, detail="PPT_API_KEY belum dikonfigurasi pada server")
    if not x_api_key or not hmac.compare_digest(x_api_key, settings.api_key):
        raise HTTPException(status_code=401, detail="API key tidak valid")


def _safe_output_name(value: str, fallback: str) -> str:
    name = Path(value).name
    name = SAFE_FILENAME.sub("_", name).strip("._") or fallback
    if not name.lower().endswith(".pptx"):
        name += ".pptx"
    return name


def _decode_png(value: str, target: Path) -> int:
    encoded = value.split(",", 1)[1] if value.startswith("data:") and "," in value else value
    try:
        raw = base64.b64decode(encoded, validate=True)
    except (binascii.Error, ValueError) as exc:
        raise HTTPException(status_code=422, detail=f"Base64 tidak valid untuk {target.name}") from exc

    if len(raw) > settings.max_asset_size_mb * 1024 * 1024:
        raise HTTPException(
            status_code=413,
            detail=f"Asset {target.name} melebihi {settings.max_asset_size_mb} MB",
        )

    try:
        with Image.open(BytesIO(raw)) as image:
            image.verify()
            if image.format != "PNG":
                raise HTTPException(status_code=422, detail=f"Asset {target.name} harus berupa PNG")
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Asset {target.name} bukan gambar valid") from exc

    target.write_bytes(raw)
    return len(raw)


@app.get("/health")
def health() -> dict[str, str | dict[str, str]]:
    weekly_status = "ready" if settings.weekly_template_path.exists() else "missing"
    monthly_status = "ready" if settings.monthly_template_path.exists() else "missing"
    return {
        "status": "ok" if weekly_status == monthly_status == "ready" else "degraded",
        "service": settings.app_name,
        "version": settings.app_version,
        # Field lama tetap ada untuk consumer health-check versi 1.0.
        "template": weekly_status,
        "templates": {
            "weekly": weekly_status,
            "monthly": monthly_status,
        },
    }


def _generate_ppt(
    request_payload: WeeklyPptRequest | MonthlyPptRequest,
    template_path: Path,
    renderer: Callable[[dict, Path, Path], Path],
    report_label: str,
    temp_prefix: str,
    fallback_output_name: str,
) -> Response:
    if not template_path.exists():
        raise HTTPException(
            status_code=500,
            detail=f"Template PowerPoint {report_label} tidak ditemukan pada server",
        )

    settings.temp_directory.mkdir(parents=True, exist_ok=True)
    output_name = _safe_output_name(request_payload.output_file_name, fallback_output_name)

    try:
        with tempfile.TemporaryDirectory(prefix=temp_prefix, dir=settings.temp_directory) as temporary:
            work_dir = Path(temporary)
            assets_dir = work_dir / "assets"
            assets_dir.mkdir()

            payload = request_payload.model_dump()
            decoded_total = 0
            chart_paths: dict[str, str] = {}
            table_paths: dict[str, str] = {}

            for key, value in payload["charts"].items():
                target = assets_dir / f"chart_{key}.png"
                decoded_total += _decode_png(value, target)
                chart_paths[key] = str(target)

            for key, value in (payload.get("tables") or {}).items():
                target = assets_dir / f"table_{key}.png"
                decoded_total += _decode_png(value, target)
                table_paths[key] = str(target)

            if decoded_total > settings.max_request_size_mb * 1024 * 1024:
                raise HTTPException(status_code=413, detail="Total asset hasil decode melebihi batas server")

            payload["charts"] = chart_paths
            payload["tables"] = table_paths or None
            output_path = work_dir / output_name
            renderer(payload, template_path, output_path)
            result = output_path.read_bytes()

        logger.info("%s PPT berhasil dibuat: %s (%d bytes)", report_label, output_name, len(result))
        return Response(
            content=result,
            media_type=PPTX_MEDIA_TYPE,
            headers={
                "Content-Disposition": f'attachment; filename="{output_name}"',
                "X-Report-Filename": output_name,
            },
        )
    except HTTPException:
        raise
    except Exception as exc:
        logger.exception("Gagal membuat %s PPT", report_label)
        raise HTTPException(status_code=500, detail="Gagal membuat PowerPoint report") from exc


@app.post("/api/v1/reports/weekly-ppt")
def generate_weekly_ppt(
    request_payload: WeeklyPptRequest,
    x_api_key: str | None = Header(default=None, alias="x-api-key"),
) -> Response:
    _authorize(x_api_key)
    return _generate_ppt(
        request_payload=request_payload,
        template_path=settings.weekly_template_path,
        renderer=render_weekly_ppt,
        report_label="Weekly",
        temp_prefix="weekly_ppt_",
        fallback_output_name="WeeklyPerformance_Report.pptx",
    )


@app.post("/api/v1/reports/monthly-ppt")
def generate_monthly_ppt(
    request_payload: MonthlyPptRequest,
    x_api_key: str | None = Header(default=None, alias="x-api-key"),
) -> Response:
    _authorize(x_api_key)
    return _generate_ppt(
        request_payload=request_payload,
        template_path=settings.monthly_template_path,
        renderer=render_monthly_ppt,
        report_label="Monthly",
        temp_prefix="monthly_ppt_",
        fallback_output_name="MonthlyPerformance_Report.pptx",
    )
