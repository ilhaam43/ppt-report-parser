from __future__ import annotations

from pathlib import Path
from typing import Any, Iterable

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt


def _iter_shapes(shapes: Iterable[Any]) -> Iterable[Any]:
    for shape in shapes:
        yield shape
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)


def _shape_text(shape: Any) -> str:
    if not getattr(shape, "has_text_frame", False):
        return ""
    return shape.text.strip()


def _find_by_text(slide: Any, needle: str, exact: bool = False) -> Any:
    needle_lower = needle.lower()
    for shape in _iter_shapes(slide.shapes):
        text = _shape_text(shape)
        if exact and text.lower() == needle_lower:
            return shape
        if not exact and needle_lower in text.lower():
            return shape
    raise KeyError(f"Shape dengan teks '{needle}' tidak ditemukan pada slide")


def _find_by_name(slide: Any, name: str) -> Any:
    for shape in slide.shapes:
        if shape.name == name:
            return shape
    raise KeyError(f"Shape bernama '{name}' tidak ditemukan pada slide")


def _set_text(shape: Any, value: Any) -> None:
    text = "-" if value is None or value == "" else str(value)
    if not getattr(shape, "has_text_frame", False):
        raise TypeError(f"Shape {shape.name!r} tidak mempunyai text frame")
    frame = shape.text_frame
    first_paragraph = frame.paragraphs[0]
    if first_paragraph.runs:
        first_paragraph.runs[0].text = text
        for run in first_paragraph.runs[1:]:
            run.text = ""
    else:
        first_paragraph.text = text
    for paragraph in frame.paragraphs[1:]:
        for run in paragraph.runs:
            run.text = ""


def _set_font_size(shape: Any, points: float) -> None:
    if not getattr(shape, "has_text_frame", False):
        return
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(points)


def _decimal_hours(value: Any) -> str:
    try:
        hours_float = float(value)
    except (TypeError, ValueError):
        return "-"
    total_minutes = int(round(hours_float * 60))
    hours, minutes = divmod(total_minutes, 60)
    return f"{hours}:{minutes:02d}"


def _percentage(value: Any) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return "-"
    if abs(number) <= 1.5:
        number *= 100
    return f"{number:.2f}%"


def _remove_shape(shape: Any) -> None:
    element = shape._element
    element.getparent().remove(element)


def _bring_to_front(shape: Any) -> None:
    element = shape._element
    parent = element.getparent()
    parent.remove(element)
    parent.append(element)


def _replace_picture(slide: Any, picture_name: str, image_path: str, new_name: str) -> Any:
    old_picture = _find_by_name(slide, picture_name)
    left, top, width, height = old_picture.left, old_picture.top, old_picture.width, old_picture.height
    _remove_shape(old_picture)
    picture = slide.shapes.add_picture(str(image_path), left, top, width, height)
    picture.name = new_name
    return picture


def _update_common_header(slide: Any, header_label: str, total_ticket: Any) -> None:
    try:
        target = _find_by_text(slide, "Total:")
        _set_text(target, f"{header_label}  |  Total: {int(float(total_ticket))} TT")
    except (KeyError, TypeError, ValueError):
        pass


def _render_report_ppt(
    payload: dict[str, Any],
    template_path: Path,
    output_path: Path,
    report_type: str,
) -> Path:
    template_path = template_path.resolve()
    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation(template_path)
    if len(prs.slides) < 4:
        raise RuntimeError("Template PPT harus memiliki minimal 4 slide")

    period = payload["period_label"]
    period_short = payload.get("period_short", period)
    is_weekly = report_type.upper() == "WEEKLY"
    report_label = "Weekly" if is_weekly else "Monthly"
    header_label = (
        payload.get("week_label", "WEEKLY")
        if is_weekly
        else payload.get("month_label") or period_short
    )
    kpi = payload["kpi"]
    sla = payload["sla"]
    charts = payload["charts"]
    tables = payload["tables"]
    narrative = payload["narrative"]

    slide1 = prs.slides[0]
    _set_text(
        _find_by_text(slide1, "Monthly Performance Report", exact=True),
        f"{report_label} Performance Report",
    )
    _set_text(_find_by_text(slide1, "Juny 2026", exact=True), period_short)

    slide2 = prs.slides[1]
    _update_common_header(slide2, header_label, kpi["total_ticket"])
    _set_text(_find_by_text(slide2, "490", exact=True), int(float(kpi["total_ticket"])))
    _set_text(_find_by_text(slide2, "363", exact=True), int(float(kpi["ticket_down"])))
    _set_text(_find_by_text(slide2, "127", exact=True), int(float(kpi["ticket_others"])))
    _set_text(_find_by_text(slide2, "3:57", exact=True), _decimal_hours(kpi["mttr_all"]))
    _set_text(_find_by_text(slide2, "3:20", exact=True), _decimal_hours(kpi["mttr_down"]))
    _set_text(_find_by_name(slide2, "Text 21"), f"All Ticket — {report_label} Period")
    _set_text(_find_by_name(slide2, "Text 22"), f"DOWN — {report_label} Period")
    _replace_picture(slide2, "Picture 37", charts["ticket_category"], "PPT_ASSET_TICKET_CATEGORY")
    _replace_picture(slide2, "Picture 39", tables["all_ticket_table"], "PPT_ASSET_ALL_TICKET")
    _replace_picture(slide2, "Picture 40", tables["down_ticket_table"], "PPT_ASSET_DOWN_TICKET")
    _replace_picture(slide2, "Picture 41", charts["trend_all"], "PPT_ASSET_TREND_ALL")
    _replace_picture(slide2, "Picture 42", charts["trend_down"], "PPT_ASSET_TREND_DOWN")
    donut_total2 = _find_by_name(slide2, "TextBox 38")
    _set_text(donut_total2, int(float(kpi["total_ticket"])))
    _bring_to_front(donut_total2)

    slide3 = prs.slides[2]
    _update_common_header(slide3, header_label, kpi["total_ticket"])
    _set_text(_find_by_text(slide3, "Top long contributor TT"), f"Top Long Contributor TT — {period_short} (DOWN)")
    _set_text(_find_by_text(slide3, "Average Each Contributor"), "Average Each Contributor (DOWN)")
    _replace_picture(slide3, "Picture 22", charts["long_contributor"], "PPT_ASSET_LONG_CONTRIBUTOR_CHART")
    _replace_picture(slide3, "Picture 21", charts["average_contributor"], "PPT_ASSET_AVG_CONTRIBUTOR_CHART")
    _replace_picture(slide3, "Picture 18", tables["long_contributor_table"], "PPT_ASSET_LONG_CONTRIBUTOR_TABLE")
    _replace_picture(slide3, "Picture 20", tables["pending_category_table"], "PPT_ASSET_PENDING_CATEGORY_TABLE")
    _replace_picture(slide3, "Picture 16", tables["travel_summary_table"], "PPT_ASSET_TRAVEL_TABLE")
    _replace_picture(slide3, "Picture 14", charts["travel_category"], "PPT_ASSET_TRAVEL_CATEGORY")
    donut_total3 = _find_by_name(slide3, "TextBox 15")
    _set_text(donut_total3, int(float(kpi["total_ticket"])))
    _bring_to_front(donut_total3)

    slide4 = prs.slides[3]
    _set_text(_find_by_text(slide4, "FE Resolution Threshold"), "Field Engineer  |  SLA - Highlights & Operational Concerns")
    _set_text(_find_by_text(slide4, "Jun 2026", exact=True), period_short)
    _set_text(_find_by_text(slide4, "Highlighted, Top Ten"), "Top 10 Longest MTTR Bersih")
    _set_text(_find_by_text(slide4, "Threshold FE Resolution Time", exact=True), "SLA Achievement Summary")
    obsolete_detail_title = _find_by_text(slide4, "Trip ticket >1 onsite", exact=True)
    achievement = (
        f"Average MTTR Bersih: {float(sla['average_mttr']):.2f} jam  |  "
        f"Total SLA: {_percentage(sla['total_achievement'])}"
    )
    _set_text(_find_by_text(slide4, "Average ALL TT Achievement"), achievement)
    _replace_picture(slide4, "Picture 63", tables["sla_summary_table"], "PPT_ASSET_SLA_SUMMARY")
    obsolete_detail_picture = _find_by_name(slide4, "Picture 84")
    _remove_shape(obsolete_detail_title)
    _remove_shape(obsolete_detail_picture)
    _replace_picture(slide4, "Picture 17", tables["top10_table"], "PPT_ASSET_TOP10")
    concern_shape = _find_by_text(slide4, "TT Duration is calculated manually")
    improvement_shape = _find_by_text(slide4, "Automation using Agentic AI")
    _set_text(concern_shape, f"⚠  {narrative['operational_concern']}")
    _set_text(improvement_shape, f"🚀  {narrative['improvement']}")
    _set_font_size(concern_shape, 12)
    _set_font_size(improvement_shape, 12)

    prs.save(output_path)
    return output_path


def render_weekly_ppt(payload: dict[str, Any], template_path: Path, output_path: Path) -> Path:
    return _render_report_ppt(payload, template_path, output_path, "WEEKLY")


def render_monthly_ppt(payload: dict[str, Any], template_path: Path, output_path: Path) -> Path:
    return _render_report_ppt(payload, template_path, output_path, "MONTHLY")
