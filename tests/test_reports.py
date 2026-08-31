from __future__ import annotations

import base64
import json
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pydantic import ValidationError

from app.config import settings
from app.main import generate_monthly_ppt, generate_weekly_ppt, health
from app.models import MonthlyPptRequest, WeeklyPptRequest
from app.renderer import render_monthly_ppt, render_weekly_ppt


ROOT = Path(__file__).resolve().parent.parent
ASSET_DIR = ROOT / "local-test" / "sample-assets"
WEEKLY_TEMPLATE = ROOT / "templates" / "TEMPLATE_FE_Weekly_Performance_Report.pptx"
MONTHLY_TEMPLATE = ROOT / "templates" / "TEMPLATE_FE_Monthly_Performance_Report.pptx"


def _load_metadata(name: str) -> dict:
    path = ROOT / "local-test" / name
    return json.loads(path.read_text(encoding="utf-8"))


def _renderer_payload(name: str) -> dict:
    payload = _load_metadata(name)
    for group in ("charts", "tables"):
        for key, filename in payload[group].items():
            payload[group][key] = str(ASSET_DIR / filename)
    return payload


def _api_payload(name: str) -> dict:
    payload = _load_metadata(name)
    for group in ("charts", "tables"):
        for key, filename in payload[group].items():
            payload[group][key] = base64.b64encode((ASSET_DIR / filename).read_bytes()).decode("ascii")
    return payload


def _slide_text(slide) -> str:
    return "\n".join((getattr(shape, "text", "") or "") for shape in slide.shapes)


class ReportRendererTests(unittest.TestCase):
    def test_weekly_renderer_regression(self) -> None:
        payload = _renderer_payload("sample_metadata.json")
        with tempfile.TemporaryDirectory() as temporary:
            output = Path(temporary) / "weekly.pptx"
            render_weekly_ppt(payload, WEEKLY_TEMPLATE, output)
            deck = Presentation(output)

        self.assertEqual(len(deck.slides), 4)
        self.assertIn("Weekly Performance Report", _slide_text(deck.slides[0]))
        self.assertIn("All Ticket — Weekly Period", _slide_text(deck.slides[1]))
        self.assertIn("DOWN — Weekly Period", _slide_text(deck.slides[1]))
        self.assertIn("W33-2026 - W34-2026", _slide_text(deck.slides[1]))

    def test_monthly_renderer(self) -> None:
        payload = _renderer_payload("sample_monthly_metadata.json")
        with tempfile.TemporaryDirectory() as temporary:
            output = Path(temporary) / "monthly.pptx"
            render_monthly_ppt(payload, MONTHLY_TEMPLATE, output)
            deck = Presentation(output)

        self.assertEqual(len(deck.slides), 4)
        self.assertIn("Monthly Performance Report", _slide_text(deck.slides[0]))
        self.assertIn("August 2026", _slide_text(deck.slides[0]))
        self.assertIn("All Ticket — Monthly Period", _slide_text(deck.slides[1]))
        self.assertIn("DOWN — Monthly Period", _slide_text(deck.slides[1]))
        self.assertIn("August 2026", _slide_text(deck.slides[1]))

    def test_report_type_is_strict(self) -> None:
        monthly_payload = _load_metadata("sample_monthly_metadata.json")
        MonthlyPptRequest(**monthly_payload)
        invalid_payload = deepcopy(monthly_payload)
        invalid_payload["report_type"] = "WEEKLY"
        with self.assertRaises(ValidationError):
            MonthlyPptRequest(**invalid_payload)

    def test_both_api_functions_return_pptx(self) -> None:
        previous_key = settings.api_key
        previous_temp = settings.temp_directory
        try:
            settings.api_key = "unit-test-key"
            with tempfile.TemporaryDirectory() as temporary:
                settings.temp_directory = Path(temporary)
                weekly_response = generate_weekly_ppt(
                    WeeklyPptRequest(**_api_payload("sample_metadata.json")),
                    "unit-test-key",
                )
                monthly_response = generate_monthly_ppt(
                    MonthlyPptRequest(**_api_payload("sample_monthly_metadata.json")),
                    "unit-test-key",
                )
        finally:
            settings.api_key = previous_key
            settings.temp_directory = previous_temp

        self.assertTrue(bytes(weekly_response.body).startswith(b"PK"))
        self.assertTrue(bytes(monthly_response.body).startswith(b"PK"))
        self.assertIn("WeeklyPerformance_LOCAL_TEST.pptx", weekly_response.headers["content-disposition"])
        self.assertIn("MonthlyPerformance_LOCAL_TEST.pptx", monthly_response.headers["content-disposition"])

    def test_health_reports_both_templates(self) -> None:
        result = health()
        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["templates"], {"weekly": "ready", "monthly": "ready"})


if __name__ == "__main__":
    unittest.main()
